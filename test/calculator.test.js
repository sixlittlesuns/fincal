const test = require('node:test')
const assert = require('node:assert/strict')
const ExcelJS = require('exceljs')
const { readTable, sha256 } = require('../data')
const { calculate, verify } = require('../engine')
const { propose } = require('../planner')

const file = (originalname, content) => ({ originalname, buffer: Buffer.from(content) })
const csv = file('cash.csv', 'date,cashflow\n2025-01-01,-1000\n2026-01-01,1100\n')
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 0.000001, actual + ' ≈ ' + expected)

test('four tools compute expected cash flow results and export an auditable formula', async () => {
  const table = await readTable(csv)
  const fields = { date: 'c0', amount: 'c1', rate: '5%' }
  const cases = [
    ['xirr', fields, 0.1, '=XIRR(A2:A3,B2:B3,0.1)'],
    ['irr', fields, 0.1, '=IRR(A2:A3,0.1)'],
    ['npv', { ...fields, zero: 'yes' }, -1000 + 1100 / 1.05, '=A2+NPV(C2,A3:A3)'],
    ['npv', fields, -1000 / 1.05 + 1100 / 1.05 ** 2, '=NPV(C2,A2:A3)'],
    ['xnpv', fields, -1000 + 1100 / 1.05, '=XNPV(C2,A2:A3,B2:B3)']
  ]
  for (const [action, args, expected, formula] of cases) {
    const { audit, signature, workbook } = await calculate(action, table, args)
    near(audit.result, expected)
    assert.equal(audit.formula, formula)
    assert.equal(audit.source_file_hash, sha256(csv.buffer))
    assert.ok(verify(audit, signature))
    assert.ok(!verify({ ...audit, result: 42 }, signature))
    const bytes = Buffer.from(workbook, 'base64')
    assert.equal(audit.workbook_hash, sha256(bytes))
    const book = new ExcelJS.Workbook()
    await book.xlsx.load(bytes)
    const cell = book.getWorksheet('计算表').getCell('E2')
    assert.equal(cell.formula, formula.slice(1))
    near(cell.result, expected)
  }
})

test('legal tools require explicit confirmation and return scoped flags', async () => {
  const fields = { lpr: '3.45%', rate: '15%', source: '测试公告', contract: '2024-01-01', confirm: 'yes' }
  await assert.rejects(calculate('lpr', null, { ...fields, confirm: '' }), /确认/)
  const { audit: cap } = await calculate('lpr', null, fields)
  near(cap.result, 0.138)
  assert.equal(cap.compliance_flag, 'above_limit')
  const { audit: equal } = await calculate('lpr', null, { ...fields, rate: '13.8%' })
  assert.equal(equal.compliance_flag, 'within_limit')
  const { audit: delay } = await calculate('delay', null, {
    confirm: 'yes', base: '100000', start: '2025-01-01', end: '2025-01-11'
  })
  near(delay.result, 175)
  assert.equal(delay.compliance_flag, 'base_user_confirmed')
})

test('invalid dates, blank amounts and source formulas cannot silently alter results', async () => {
  const fields = { date: 'c0', amount: 'c1' }
  const bad = await readTable(file('cash.txt', 'date\tamount\n2025-02-30\t10\n2026-01-01\t-8'))
  await assert.rejects(calculate('xirr', bad, fields), /第 2 行.*日期/)
  const blank = await readTable(file('cash.csv', 'date,amount\n2025-01-01,\n2026-01-01,-8'))
  await assert.rejects(calculate('xirr', blank, fields), /第 2 行.*数值/)
  const book = new ExcelJS.Workbook()
  book.addWorksheet('忽略').addRows([['date', 'amount'], ['2025-01-01', 50]])
  book.addWorksheet('选择').addRows([['date', 'amount'],
    [new Date('2025-01-01'), -1000], [new Date('2026-01-01'), 1100]])
  const good = await readTable(file('cash.xlsx', await book.xlsx.writeBuffer()), '1')
  near((await calculate('xirr', good, fields)).audit.result, 0.1)
  book.getWorksheet('选择').getCell('B3').value = { formula: '1000+100', result: 1100 }
  const formula = await readTable(file('cash.xlsx', await book.xlsx.writeBuffer()), '1')
  await assert.rejects(calculate('xirr', formula, fields), /第 3 行.*公式/)
})

test('OpenAI boundary uses strict calls and validates returned column IDs', async t => {
  const previousKey = process.env.OPENAI_API_KEY
  process.env.OPENAI_API_KEY = 'mock'
  t.after(() => {
    if (previousKey === undefined) delete process.env.OPENAI_API_KEY
    else process.env.OPENAI_API_KEY = previousKey
  })
  let args = { amount: 'c1', date: 'c0' }
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    const body = JSON.parse(options.body)
    assert.equal(body.tool_choice, 'required')
    assert.equal(body.parallel_tool_calls, false)
    assert.ok(body.tools.every(tool => tool.function.strict))
    assert.deepEqual(Object.keys(JSON.parse(body.messages[1].content)), ['question', 'columns'])
    return new Response(JSON.stringify({ choices: [{ message: {
      tool_calls: [{ function: { name: 'calculate_xirr', arguments: JSON.stringify(args) } }]
    } }] }))
  })
  const table = await readTable(csv)
  assert.deepEqual(await propose('用日期和金额计算 XIRR', table.columns), { action: 'xirr', ...args })
  args = { ...args, inventedRate: 42 }
  await assert.rejects(propose('用日期和金额计算 XIRR', table.columns), /未通过验证/)
})
