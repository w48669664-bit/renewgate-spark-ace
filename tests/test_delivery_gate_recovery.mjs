// Tests BEFORE (upstream HEAD) vs AFTER (harness_patch/delivery_gate_hardening.patch)
// for the 4 .xlsx integrity defect classes + custom skills_op_* sourceEvidence collection.
// Uses Node built-in node:test and constructs minimal valid OOXML .xlsx zip fixtures via upstream's fflate.
import test from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { execFileSync } from 'node:child_process'
import { pathToFileURL } from 'node:url'
import { createRequire } from 'node:module'

const UPSTREAM = '/Users/sheffett/Desktop/spark-ace-harness-upstream'
const PATCH_FILE = path.resolve(path.dirname(new URL(import.meta.url).pathname), '../harness_patch/delivery_gate_hardening.patch')
const RENEWGATE_WORKBOOK = path.resolve(path.dirname(new URL(import.meta.url).pathname), '../output/renewal_audit.xlsx')

const corePkg = path.join(UPSTREAM, 'packages/core/package.json')
const { zipSync, strToU8 } = createRequire(corePkg)('fflate')

const upstreamCheck = await import(pathToFileURL(path.join(UPSTREAM, 'packages/core/src/policy/delivery-check.js')).href)
const upstreamGate = await import(pathToFileURL(path.join(UPSTREAM, 'packages/core/src/extension/delivery-gate.js')).href)

function buildPatchedModules() {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'renewgate-patch-test-'))
  const extDir = path.join(root, 'packages/core/src/extension')
  const polDir = path.join(root, 'packages/core/src/policy')
  fs.mkdirSync(extDir, { recursive: true })
  fs.mkdirSync(polDir, { recursive: true })
  fs.cpSync(path.join(UPSTREAM, 'packages/core/src/policy'), polDir, { recursive: true })
  fs.copyFileSync(path.join(UPSTREAM, 'packages/core/src/extension/delivery-gate.js'), path.join(extDir, 'delivery-gate.js'))
  fs.writeFileSync(path.join(root, 'package.json'), JSON.stringify({ type: 'module' }))
  // Symlink upstream node_modules so bare import 'fflate' resolves identically without mutating upstream.
  fs.symlinkSync(path.join(UPSTREAM, 'packages/core/node_modules'), path.join(root, 'packages/core/node_modules'))
  execFileSync('git', ['init', '-q'], { cwd: root })
  execFileSync('git', ['apply', '--check', PATCH_FILE], { cwd: root })
  execFileSync('git', ['apply', PATCH_FILE], { cwd: root })
  return {
    root,
    checkPath: path.join(polDir, 'delivery-check.js'),
    gatePath: path.join(extDir, 'delivery-gate.js'),
  }
}

function makeXlsx({ sheets, sharedStrings = [] }) {
  const files = {}
  files['[Content_Types].xml'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    (sharedStrings.length ? '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' : '') +
    '</Types>',
  )
  files['_rels/.rels'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>',
  )
  files['xl/workbook.xml'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets>' +
    sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
    '</sheets></workbook>',
  )
  files['xl/_rels/workbook.xml.rels'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    (sharedStrings.length ? `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` : '') +
    '</Relationships>',
  )
  if (sharedStrings.length) {
    files['xl/sharedStrings.xml'] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">` +
      sharedStrings.map(s => `<si><t>${s}</t></si>`).join('') +
      '</sst>',
    )
  }
  sheets.forEach((s, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      s.rows.join('') +
      '</sheetData></worksheet>',
    )
  })
  return zipSync(files)
}

function makeFakeKernel(activeTools = ['artifact']) {
  const handlers = new Map()
  return {
    on(name, fn) {
      const list = handlers.get(name) || []
      list.push(fn)
      handlers.set(name, list)
    },
    getActiveTools() { return activeTools },
    emit(name, event) {
      let out
      for (const fn of handlers.get(name) || []) out = fn(event) ?? out
      return out
    },
  }
}

const patched = buildPatchedModules()
const patchedCheck = await import(pathToFileURL(patched.checkPath).href)
const patchedGate = await import(pathToFileURL(patched.gatePath).href)
const workdir = fs.mkdtempSync(path.join(os.tmpdir(), 'renewgate-fixtures-'))

test.after(() => {
  fs.rmSync(patched.root, { recursive: true, force: true })
  fs.rmSync(workdir, { recursive: true, force: true })
})

test('defect 1: unfilled {template_placeholder} in sharedStrings and inlineStr', () => {
  const sharedFile = path.join(workdir, 'placeholder_shared.xlsx')
  fs.writeFileSync(sharedFile, makeXlsx({
    sharedStrings: ['Metric', 'Value', '{total_exposure}', 'Summary'],
    sheets: [{
      name: 'Executive_Summary',
      rows: [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
        '<row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2" t="s"><v>2</v></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(sharedFile), null, 'upstream misses sharedStrings placeholder')
  assert.match(patchedCheck.deliverableProblem(sharedFile) || '', /placeholder.*\{total_exposure\}/i)

  const inlineFile = path.join(workdir, 'placeholder_inline.xlsx')
  fs.writeFileSync(inlineFile, makeXlsx({
    sheets: [{
      name: 'Executive_Summary',
      rows: [
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Metric</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>',
        '<row r="2"><c r="A2" t="inlineStr"><is><t>Exposure</t></is></c><c r="B2" t="inlineStr"><is><t>{annual_total:.2f}</t></is></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(inlineFile), null, 'upstream misses inlineStr placeholder')
  assert.match(patchedCheck.deliverableProblem(inlineFile) || '', /placeholder.*\{annual_total:\.2f\}/i)
})

test('defect 2: Excel formula error cells (t="e" and literal error tokens)', () => {
  const errTypeFile = path.join(workdir, 'error_type.xlsx')
  fs.writeFileSync(errTypeFile, makeXlsx({
    sharedStrings: ['Contract', 'Result'],
    sheets: [{
      name: 'Renewal_Audit_Queue',
      rows: [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
        '<row r="2"><c r="A2" t="inlineStr"><is><t>CTR-01</t></is></c><c r="B2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(errTypeFile), null, 'upstream misses t="e" formula error')
  assert.match(patchedCheck.deliverableProblem(errTypeFile) || '', /formula error.*#DIV\/0!/i)

  const errTokenFile = path.join(workdir, 'error_token.xlsx')
  fs.writeFileSync(errTokenFile, makeXlsx({
    sharedStrings: ['Contract', 'Result', '#REF!'],
    sheets: [{
      name: 'Renewal_Audit_Queue',
      rows: [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
        '<row r="2"><c r="A2" t="inlineStr"><is><t>CTR-02</t></is></c><c r="B2" t="s"><v>2</v></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(errTokenFile), null, 'upstream misses #REF! token')
  assert.match(patchedCheck.deliverableProblem(errTokenFile) || '', /formula error.*#REF!/i)
})

test('defect 3: formula cells missing cached <v> values (and empty non-str <v>)', () => {
  const missingVFile = path.join(workdir, 'missing_cached_v.xlsx')
  fs.writeFileSync(missingVFile, makeXlsx({
    sharedStrings: ['Item', 'Amount', 'CTR-01', 'Total'],
    sheets: [{
      name: 'Executive_Summary',
      rows: [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
        '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>24000</v></c></row>',
        '<row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><f>SUM(B2:B2)</f></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(missingVFile), null, 'upstream misses formula without cached <v>')
  assert.match(patchedCheck.deliverableProblem(missingVFile) || '', /missing cached <v>.*Executive_Summary!B3/i)

  const emptyNumVFile = path.join(workdir, 'empty_numeric_v.xlsx')
  fs.writeFileSync(emptyNumVFile, makeXlsx({
    sharedStrings: ['Item', 'Amount', 'Total'],
    sheets: [{
      name: 'Executive_Summary',
      rows: [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
        '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><f>10+20</f><v></v></c></row>',
      ],
    }],
  }))
  assert.equal(upstreamCheck.deliverableProblem(emptyNumVFile), null, 'upstream misses empty numeric cached <v>')
  assert.match(patchedCheck.deliverableProblem(emptyNumVFile) || '', /missing cached <v>/i)
})

test('defect 4: header-only secondary review-queue sheet when sibling sheet has flagged rows', () => {
  const emptyReviewFile = path.join(workdir, 'empty_review_queue.xlsx')
  fs.writeFileSync(emptyReviewFile, makeXlsx({
    sharedStrings: ['Contract', 'Tier', 'CTR-22', 'CONFLICT_HOLD', 'Reason'],
    sheets: [
      {
        name: 'Renewal_Audit_Queue',
        rows: [
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
          '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>',
        ],
      },
      {
        name: 'Human_Review_Queue',
        rows: [
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>4</v></c></row>',
        ],
      },
    ],
  }))
  assert.equal(upstreamCheck.deliverableProblem(emptyReviewFile), null, 'upstream misses header-only review sheet')
  assert.match(patchedCheck.deliverableProblem(emptyReviewFile) || '', /header-only review sheet.*Human_Review_Queue/i)
})

test('clean workbook with cached formulas (including empty string t="str") and populated review queue passes', () => {
  const cleanFile = path.join(workdir, 'clean.xlsx')
  fs.writeFileSync(cleanFile, makeXlsx({
    sharedStrings: ['Contract', 'Tier', 'Amount', 'Note', 'CTR-01', 'ACTION_NOW', 'CTR-22', 'CONFLICT_HOLD', 'Verified 2026-12-30'],
    sheets: [
      {
        name: 'Renewal_Audit_Queue',
        rows: [
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>',
          '<row r="2"><c r="A2" t="s"><v>4</v></c><c r="B2" t="s"><v>5</v></c><c r="C2"><v>24000</v></c><c r="D2" t="str"><f>IF(B2="CLEAR","","")</f><v></v></c></row>',
          '<row r="3"><c r="A3" t="s"><v>6</v></c><c r="B3" t="s"><v>7</v></c><c r="C3"><f>SUM(C2:C2)</f><v>24000</v></c><c r="D3" t="s"><v>8</v></c></row>',
        ],
      },
      {
        name: 'Human_Review_Queue',
        rows: [
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>',
          '<row r="2"><c r="A2" t="s"><v>6</v></c><c r="B2" t="s"><v>7</v></c></row>',
        ],
      },
    ],
  }))
  assert.equal(upstreamCheck.deliverableProblem(cleanFile), null)
  assert.equal(patchedCheck.deliverableProblem(cleanFile), null)
})

test('delivery-gate.js: custom skills_op_* collects sourceEvidence dates while excluding output/ paths', () => {
  const caseDir = fs.mkdtempSync(path.join(workdir, 'gate-case-'))
  const outDir = path.join(caseDir, 'output')
  fs.mkdirSync(outDir, { recursive: true })
  const report = path.join(outDir, 'renewal_audit.md')
  // Contains grounded date 2027-02-28 (returned by custom skill reading data/) and hallucinated date 2029-09-09.
  fs.writeFileSync(report, '# Renewal Summary\nTerm end: 2027-02-28\nHallucinated deadline: 2029-09-09\n')

  const runScenario = (gateMod, { readTarget, toolName }) => {
    const kernel = makeFakeKernel(['artifact'])
    gateMod.registerDeliveryGate(kernel, { cwd: () => caseDir })
    kernel.emit('input', { source: 'user', text: 'Audit the contract portfolio.' })
    kernel.emit('tool_execution_start', { toolCallId: 'src1', toolName, args: readTarget })
    kernel.emit('tool_execution_end', {
      toolCallId: 'src1',
      isError: false,
      result: { content: 'CTR-01 term_end=2027-02-28 notice_days=60 deadline=2026-12-30' },
    })
    kernel.emit('tool_execution_start', { toolCallId: 'art1', toolName: 'artifact', args: { paths: ['output/renewal_audit.md'] } })
    kernel.emit('tool_execution_end', { toolCallId: 'art1', isError: false, result: {} })
    return kernel.emit('agent_before_settle', { outcome: 'completed', entries: [] })
  }

  // BEFORE: upstream ignores skills_op_renew_gate_inspect_portfolio -> sourceEvidence stays empty -> misses 2029-09-09.
  const before = runScenario(upstreamGate, {
    toolName: 'skills_op_renew_gate_inspect_portfolio',
    readTarget: { data_dir: 'data' },
  })
  assert.equal(before, undefined, 'upstream misses ungrounded date from custom skills_op_*')

  // AFTER: hardened gate collects dates from skills_op_* reading data/ -> catches 2029-09-09!
  const after = runScenario(patchedGate, {
    toolName: 'skills_op_renew_gate_inspect_portfolio',
    readTarget: { data_dir: 'data' },
  })
  assert.equal(after?.continue, true, 'patched gate triggers correction loop')
  assert.match(after?.entries?.[0]?.content || '', /2029-09-09/)

  // EXCLUSION: output-only skills_op_* call must NOT self-ground dates from output/ files.
  const afterOutputOnly = runScenario(patchedGate, {
    toolName: 'skills_op_renew_gate_write_report',
    readTarget: { output: 'output/renewal_audit.md' },
  })
  assert.equal(afterOutputOnly, undefined, 'output-only tool is excluded from sourceEvidence')

  const afterOutputRead = runScenario(patchedGate, {
    toolName: 'skills_op_renew_gate_read_output',
    readTarget: { file: 'output/renewal_audit.md' },
  })
  assert.equal(afterOutputRead, undefined, 'output/ file read is excluded from sourceEvidence')
})

if (fs.existsSync(RENEWGATE_WORKBOOK)) {
  test('real RenewGate output/renewal_audit.xlsx passes hardened delivery gate', () => {
    assert.equal(patchedCheck.deliverableProblem(RENEWGATE_WORKBOOK), null)
    assert.equal(patchedCheck.spreadsheetArithmeticProblem(RENEWGATE_WORKBOOK), null)
  })
}
