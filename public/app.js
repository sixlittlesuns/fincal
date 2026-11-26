const byId = id => document.getElementById(id)
const form = byId('calculator')
const action = byId('action')
const source = byId('source')
const sheet = byId('sheet')
const delimiter = byId('delimiter')
const amount = byId('amount')
const date = byId('date')
const plan = byId('plan')
const question = byId('question')
const confirmFormula = byId('confirm-formula')
let draft
const status = byId('status')
let table
let current
let aiAvailable = false
let busy = false
let revision = 0
let inspection = 0

function options(select, items, placeholder) {
  select.replaceChildren()
  if (placeholder) select.add(new Option(placeholder, ''))
  items.forEach(({ label, id }) => select.add(new Option(label, id)))
}

function toggle(id, show) {
  const element = byId(id)
  element.hidden = !show
  const inputs = element.matches('fieldset') ? [element] : element.querySelectorAll('input,select')
  for (const input of inputs) input.disabled = !show
}

function refresh() {
  const mode = action.value
  const cash = !['lpr', 'delay'].includes(mode)
  toggle('cash', cash)
  toggle('lpr', mode === 'lpr')
  toggle('delay', mode === 'delay')
  toggle('date-label', mode.startsWith('x'))
  toggle('discount', mode.endsWith('npv'))
  byId('discount-rate').required = mode.endsWith('npv')
  toggle('zero', mode === 'npv')
  byId('delimiter-label').hidden = /\.xlsx$/i.test(source.files[0]?.name ?? '')
  byId('run').disabled = busy || (cash && !table)
  const direct = question.value.trim().startsWith('=')
  plan.textContent = direct ? '运行公式' : '生成计算方案'
  plan.disabled = busy || !table || !question.value.trim() || (!direct && !aiAvailable)
  confirmFormula.hidden = !draft
  confirmFormula.disabled = busy
}

async function post(endpoint, body) {
  const response = await fetch('/api/' + endpoint, { method: 'POST', body })
  const result = await response.json()
  if (!response.ok) throw new Error(result.error || '请求失败')
  return result
}

function sourceData() {
  const body = new FormData()
  body.set('file', source.files[0])
  body.set('sheet', sheet.value || '0')
  body.set('delimiter', delimiter.value)
  if (table) body.set('expected_hash', table.hash)
  return body
}

function clearResult() {
  draft = null
  confirmFormula.hidden = true
  current = null
  byId('result').hidden = true
  byId('empty').hidden = false
}

async function inspect() {
  revision++
  const token = ++inspection
  table = null
  clearResult()
  status.textContent = ''
  byId('table-info').textContent = ''
  byId('column-guide').hidden = true
  byId('sheet-label').hidden = true
  options(amount, [], '选择列')
  options(date, [], '选择列')
  refresh()
  if (!source.files.length) return
  try {
    const data = await post('inspect', sourceData())
    if (token !== inspection) return
    table = data
    options(sheet, data.sheets.map((label, id) => ({ label, id })))
    sheet.value = data.index
    byId('sheet-label').hidden = !/\.xlsx$/i.test(source.files[0].name)
    options(amount, data.columns, '选择金额列')
    options(date, data.columns, '选择日期列')
    amount.value = data.columns.find(c => /^(cashflow|amount|现金流|金额)$/i.test(c.label))?.id || ''
    byId('column-guide').textContent = '公式列编号（数值 N、日期 D、利率 R）' + data.columns.map(c => c.id.slice(1) + '＝' + c.label).join('，')
    byId('column-guide').hidden = false
    date.value = data.columns.find(c => /^(date|日期|交易日期)$/i.test(c.label))?.id || ''
    byId('table-info').textContent = '已读取 ' + data.rows + ' 行数据'
  } catch (error) {
    if (token === inspection) status.textContent = error.message
  } finally {
    refresh()
  }
}

source.addEventListener('change', () => {
  sheet.replaceChildren()
  inspect()
})
sheet.addEventListener('change', inspect)
delimiter.addEventListener('change', inspect)
form.addEventListener('change', event => {
  if ([source, sheet, delimiter].includes(event.target)) return
  revision++
  clearResult()
  status.textContent = ''
  refresh()
})

question.addEventListener('input', () => {
  revision++
  clearResult()
  status.textContent = ''
  refresh()
})

async function runFormula(expression) {
  const body = sourceData()
  body.set('action', 'formula')
  body.set('expression', expression)
  await runCalculation(body)
}

plan.addEventListener('click', async () => {
  const value = question.value.trim()
  if (value.startsWith('=')) {
    await runFormula(value)
    return
  }
  const token = revision
  clearResult()
  busy = true
  refresh()
  status.textContent = '正在生成计算方案…'
  const body = sourceData()
  body.set('question', value)
  try {
    const proposal = await post('formula-plan', body)
    if (token !== revision) return
    if (proposal.clarification) {
      status.textContent = proposal.clarification
      return
    }
    draft = proposal.formula
    status.textContent = '待确认公式 ' + draft + '。引用列 ' + (proposal.columns.join('、') || '无')
  } catch (error) {
    if (token === revision) status.textContent = error.message
  } finally {
    busy = false
    refresh()
  }
})
confirmFormula.addEventListener('click', () => runFormula(draft))

function render(data) {
  const audit = data.audit
  byId('value').textContent = audit.unit === 'rate'
    ? new Intl.NumberFormat('zh-CN', { style: 'percent', maximumFractionDigits: 8 }).format(audit.result)
    : new Intl.NumberFormat('zh-CN', { maximumFractionDigits: 8 }).format(audit.result)
  byId('value').title = String(audit.result)
  byId('formula').textContent = audit.formula
  byId('hash').textContent = audit.input_data_hash
  byId('explanation').textContent = data.explanation
  byId('flag').textContent = {
    not_applicable: '该工具无适用规则检查',
    above_limit: '约定年利率高于所填 LPR 对应的上限',
    within_limit: '约定年利率在所填 LPR 对应的上限内',
    base_user_confirmed: '计息基数及区间已由用户确认'
  }[audit.compliance_flag] || audit.compliance_flag
  byId('check-label').hidden = byId('check-formula').hidden = !audit.compliance_formula
  byId('check-formula').textContent = audit.compliance_formula || ''
  byId('rule-wrap').hidden = !audit.rule_url
  if (audit.rule_url) byId('rule').href = audit.rule_url
  byId('empty').hidden = true
  byId('result').hidden = false
}

form.addEventListener('submit', async event => {
  event.preventDefault()
  if (busy) return
  const body = new FormData(form)
  if (body.has('file')) body.set('expected_hash', table?.hash || '')
  if (!body.get('file')?.size) body.delete('file')
  await runCalculation(body)
})

async function runCalculation(body) {
  const token = revision
  clearResult()
  busy = true
  refresh()
  status.textContent = '正在运行 Excel 公式…'
  try {
    const data = await post('calculate', body)
    if (token !== revision) return
    current = data
    render(data)
    status.textContent = ''
  } catch (error) {
    if (token === revision) status.textContent = error.message
  } finally {
    busy = false
    refresh()
  }
}

function download(blob, name) {
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

byId('download-book').addEventListener('click', () => {
  const bytes = Uint8Array.from(atob(current.workbook), char => char.charCodeAt(0))
  download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'calculation.xlsx')
})
byId('download-audit').addEventListener('click', () => {
  const { audit, signature } = current
  download(new Blob([JSON.stringify({ audit, signature }, null, 2)], { type: 'application/json' }), 'audit.json')
})
byId('verify').addEventListener('submit', async event => {
  event.preventDefault()
  const button = event.currentTarget.querySelector('button')
  const feedback = byId('verify-status')
  button.disabled = true
  try {
    const result = await post('verify', new FormData(event.currentTarget))
    feedback.textContent = !result.signature_valid ? '审计签名无效，或签名密钥与出具时不同' :
      result.workbook_matches ? '签名有效，工作簿与原始导出文件一致' : '签名有效，但工作簿内容已变化'
  } catch (error) {
    feedback.textContent = error.message
  } finally {
    button.disabled = false
  }
})

refresh()
fetch('/api/config').then(response => response.json()).then(config => {
  aiAvailable = config.aiAvailable
  byId('ai-status').textContent = aiAvailable ? '生成方案时会发送问题和列名。也可直接输入公式，例如 =SUM(N1)。' : '自然语言需要配置 OpenAI API Key。可在同一文本框直接输入公式，例如 =SUM(N1)。'
  refresh()
}).catch(() => { byId('ai-status').textContent = '暂时无法读取 AI 配置。' })
