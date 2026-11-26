const { check, column, day, number } = require('./data')

const functions = [
  'SUM', 'AVERAGE', 'COUNT', 'MIN', 'MAX', 'MEDIAN', 'ABS', 'ROUND',
  'ROUNDUP', 'ROUNDDOWN', 'POWER', 'SQRT', 'IF', 'AND', 'OR',
  'SUMIF', 'COUNTIF', 'SUMIFS', 'COUNTIFS', 'SUMPRODUCT',
  'IRR', 'XIRR', 'NPV', 'XNPV', 'PMT', 'PV', 'FV', 'RATE', 'NPER',
  'INDEX', 'ROWS', 'LARGE', 'SMALL', 'DATE', 'DAYS'
]
const permitted = new Set(functions)
const conversions = { N: number, D: day, R: value => number(value, true) }

function compile(expression, table) {
  check(typeof expression === 'string' && expression.length <= 1200 && expression.startsWith('='), '请输入以等号开头的公式')
  const tokens = expression.slice(1).match(/[A-Za-z][A-Za-z0-9]*|\d+(?:\.\d+)?|\s+|[+*/^%(),=<>-]|./gs) ?? []
  const refs = new Map()
  const formula = '=' + tokens.map((token, i) => {
    if (/^\s+$/.test(token) || /^\d+(?:\.\d+)?$/.test(token) || /^[+*/^%(),=<>-]$/.test(token)) return token
    const name = token.toUpperCase()
    if (permitted.has(name) && tokens.slice(i + 1).find(next => !/^\s+$/.test(next)) === '(') return name
    const ref = /^([NDR])(0|[1-9]\d?)$/.exec(name)
    const source = ref && table.columns.find(entry => entry.id === 'c' + ref[2])
    check(source, '公式包含不可用的函数、列或符号：' + token)
    if (!refs.has(name)) {
      check(refs.size < 16, '一条公式最多可引用 16 个数据列')
      const index = refs.size + 1
      const letter = String.fromCharCode(65 + index)
      refs.set(name, { source, type: ref[1], index, range: letter + '2:' + letter + (table.records.length + 1) })
    }
    return refs.get(name).range
  }).join('')
  return { formula, refs: [...refs.values()] }
}

function formulaLayout(expression, table) {
  const { formula, refs } = compile(expression, table)
  const values = refs.map(ref => column(table, ref.source.id, conversions[ref.type]))
  const rows = [['计算结果', ...refs.map(ref => ref.source.label)]]
  for (let i = 0; i < table.records.length; i++) {
    rows.push([i === 0 ? formula : null, ...values.map(col => col[i])])
  }
  return { rows, position: 0, unit: 'number', dateColumns: refs.filter(ref => ref.type === 'D').map(ref => ref.index + 1) }
}

module.exports = { compile, formulaLayout, functions }
