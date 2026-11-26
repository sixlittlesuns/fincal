const { createHmac, timingSafeEqual, randomBytes } = require('node:crypto')
const { HyperFormula } = require('hyperformula')
const ExcelJS = require('exceljs')
const { check, column, day, number, sha256 } = require('./data')

const { formulaLayout } = require('./formula')

const signingKey = process.env.AUDIT_HMAC_KEY || randomBytes(32)
const rule = {
  lpr: 'https://cicc.court.gov.cn/html/1/218/62/84/12844.html',
  delay: 'https://www.court.gov.cn/zixun/xiangqing/6628.html'
}
const descriptions = {
  formula: '按已确认的公式和上传的数据计算。工作簿保留计算实际引用的数据列。',
  xirr: '使用实际日期求年化内部收益率。初始猜测值固定为 10%。现金流多次变号时可能存在多个解。',
  xnpv: '以首笔现金流日期为估值日，按实际天数和年折现率计算净现值。',
  irr: '按源表顺序求等间隔现金流的每期内部收益率。初始猜测值固定为 10%。现金流多次变号时可能存在多个解。',
  npv: '按源表顺序折现。计算表中的 NPV 从第 1 期折现，只有勾选首笔为第 0 期时才把它直接加回。',
  lpr: '比较约定年利率与合同成立时一年期 LPR 的四倍。仅检查所填的单项利率，费用、过渡规则及案件适用性由律师核定。',
  delay: '按确认的单一余额区间计算加倍部分债务利息。计息天数为结束日减开始日。遇到清偿、扣除期间或余额变化，应分段处理。'
}

function layout(action, table, fields) {
  if (action === 'lpr') {
    check(fields.confirm === 'yes', '请确认适用四倍规则及所填 LPR 的口径')
    const rate = number(fields.rate, true)
    const lpr = number(fields.lpr, true)
    check(rate >= 0 && lpr > 0 && lpr <= 1, '请填写有效利率和 LPR，例如 3.45%')
    check(fields.source?.trim() && fields.source.length <= 300, '请填写 LPR 公告日期及来源')
    return {
      rows: [['约定年利率', '合同成立时一年期 LPR', '合同成立日', 'LPR 来源', '司法保护上限', '利率检查'],
        [rate, lpr, day(fields.contract), fields.source.trim(), '=4*B2', '=IF(A2>E2,"above_limit","within_limit")']],
      position: 4, dateColumns: [3], flagPosition: 5, unit: 'rate', rule: rule.lpr
    }
  }
  if (action === 'delay') {
    check(fields.confirm === 'yes', '请确认区间、计息基数及规则适用性')
    const base = number(fields.base)
    const start = day(fields.start)
    const end = day(fields.end)
    check(base >= 0 && start >= day('2014-08-01') && end >= start, '请检查余额与日期，起算日不得早于 2014-08-01，终止日不得早于起算日')
    return {
      rows: [['未清偿计息基数', '计息开始日', '计息结束日', '法定日利率', '加倍部分债务利息', '基数检查'],
        [base, start, end, 0.000175, '=A2*D2*(C2-B2)', 'base_user_confirmed']],
      position: 4, dateColumns: [2, 3], unit: 'amount', flagPosition: 5, rule: rule.delay
    }
  }

  check(['xirr', 'xnpv', 'irr', 'npv'].includes(action), '未知计算工具')
  check(table, '请上传现金流文件')
  const amounts = column(table, fields.amount, number)
  const isDated = action.startsWith('x')
  const hasRate = action.endsWith('npv')
  const dates = isDated ? column(table, fields.date, day) : []
  check(!isDated || dates.every(date => date >= dates[0]), '现金流日期不能早于首行日期')
  const rate = hasRate ? number(fields.rate, true) : null
  check(!hasRate || rate > -1, '折现率必须大于 -100%')
  check(hasRate || (amounts.some(x => x > 0) && amounts.some(x => x < 0)), 'IRR/XIRR 需要至少一笔正现金流和一笔负现金流')
  if (action === 'xirr') check(dates.some(date => date !== dates[0]), 'XIRR 需要至少两个不同日期')
  const endRow = amounts.length + 1
  const cash = 'A2:A' + endRow
  const time = 'B2:B' + endRow
  const zero = action === 'npv' && fields.zero === 'yes'
  check(!zero || amounts.length > 1, '包含第 0 期时还需至少一笔后续现金流')
  const formulas = {
    xirr: `=XIRR(${cash},${time},0.1)`,
    xnpv: `=XNPV(C2,${cash},${time})`,
    irr: `=IRR(${cash},0.1)`,
    npv: zero ? `=A2+NPV(C2,A3:A${endRow})` : `=NPV(C2,${cash})`
  }
  const rows = [['现金流', '现金流日期', '折现率', '源表行号', '计算结果']]
  amounts.forEach((value, i) => {
    rows.push([value, dates[i] ?? null, i === 0 ? rate : null, table.records[i].row, i === 0 ? formulas[action] : null])
  })
  return { rows, position: 4, dateColumns: isDated ? [2] : [], unit: hasRate ? 'amount' : 'rate' }
}

function signature(payload) {
  return createHmac('sha256', signingKey).update(JSON.stringify(payload)).digest('hex')
}

function verify(payload, mac) {
  return Boolean(payload && typeof mac === 'string' && /^[0-9a-f]{64}$/.test(mac) &&
    timingSafeEqual(Buffer.from(signature(payload), 'hex'), Buffer.from(mac, 'hex')))
}

async function calculate(action, table, fields) {
  const spec = action === 'formula' ? formulaLayout(fields.expression, table) : layout(action, table, fields)
  const { rows, position, flagPosition, unit, dateColumns } = spec
  // Only validated formula cells are passed to HyperFormula.
  const hfRows = rows.map((row, i) => row.map((value, col) => {
    if (i === 1 && (col === position || (action === 'lpr' && col === flagPosition))) return value
    return typeof value === 'number' ? value : null
  }))
  const engine = HyperFormula.buildFromArray(hfRows, {
    licenseKey: process.env.HYPERFORMULA_LICENSE_KEY || 'gpl-v3'
  })
  let result
  let complianceFlag = 'not_applicable'
  try {
    result = engine.getCellValue({ sheet: 0, row: 1, col: position })
    check(typeof result === 'number' && Number.isFinite(result),
      'Excel 公式无法得到数值：' + (result?.value || result?.type || '结果无效'))
    if (flagPosition !== undefined) {
      complianceFlag = action === 'delay' ? rows[1][flagPosition] :
        engine.getCellValue({ sheet: 0, row: 1, col: flagPosition })
      check(typeof complianceFlag === 'string', '合规规则计算失败')
    }
  } finally {
    engine.destroy()
  }
  const formula = rows[1][position]
  const inputDataHash = sha256(JSON.stringify({ action, rows, source: table?.hash ?? null, sheet: table?.index ?? null }))
  const book = new ExcelJS.Workbook()
  const sheet = book.addWorksheet('计算表')
  sheet.addRows(rows)
  sheet.getCell(2, position + 1).value = { formula: formula.slice(1), result }
  if (action === 'lpr') {
    sheet.getCell(2, 6).value = { formula: rows[1][5].slice(1), result: complianceFlag }
    sheet.getCell('A2').numFmt = sheet.getCell('B2').numFmt = '0.00%'
  }
  if (action === 'delay') sheet.getCell('D2').numFmt = '0.0000%'
  if (['npv', 'xnpv'].includes(action)) sheet.getCell('C2').numFmt = '0.00%'
  if (unit === 'rate') sheet.getCell('E2').numFmt = '0.000000%'
  dateColumns.forEach(col => { sheet.getColumn(col).numFmt = 'yyyy-mm-dd' })
  sheet.columns.forEach(col => { col.width = 24 })
  sheet.getRow(1).font = { bold: true }
  sheet.views = [{ state: 'frozen', ySplit: 1 }]
  book.calcProperties.fullCalcOnLoad = true
  const auditSheet = book.addWorksheet('审计')
  auditSheet.addRows([['工具', action], ['输入 SHA-256', inputDataHash],
    ['原文件 SHA-256', table?.hash], ['工作表', table?.sheets[table.index]],
    ['金额列', fields.amount ? table?.columns.find(c => c.id === fields.amount)?.label : null],
    ['日期列', ['xirr', 'xnpv'].includes(action) ? table?.columns.find(c => c.id === fields.date)?.label : null],
    ['规则来源', spec.rule], ['计算口径', descriptions[action]], ['HyperFormula', HyperFormula.version]])
  auditSheet.getColumn(1).width = 24
  auditSheet.getColumn(2).width = 88
  const workbook = Buffer.from(await book.xlsx.writeBuffer())
  const audit = {
    version: 1, tool: 'calculate_' + action, result, unit, formula, input_data_hash: inputDataHash,
    source_file_hash: table?.hash ?? null, sheet: table?.sheets[table.index] ?? null,
    compliance_flag: complianceFlag, compliance_formula: action === 'lpr' ? rows[1][5] : null,
    rule_url: spec.rule ?? null, engine_version: HyperFormula.version, workbook_hash: sha256(workbook)
  }
  return { audit, signature: signature(audit), workbook: workbook.toString('base64'), explanation: descriptions[action] }
}

module.exports = { calculate, verify, descriptions }
