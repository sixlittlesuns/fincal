const { createHash } = require('node:crypto')
const ExcelJS = require('exceljs')
const { parse } = require('csv-parse/sync')
const yauzl = require('yauzl')

const MAX_ROWS = 10000
const MAX_COLS = 100
const sha256 = value => createHash('sha256').update(value).digest('hex')
function check(condition, message) {
  if (!condition) throw new Error(message)
}

function day(value) {
  const text = value instanceof Date ? value.toISOString().slice(0, 10) : String(value).trim()
  const parts = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})$/.exec(text)
  check(parts, '日期须为 YYYY-MM-DD 或 YYYY/MM/DD')
  const year = Number(parts[1]), month = Number(parts[3]), date = Number(parts[4])
  const time = Date.UTC(year, month - 1, date)
  const iso = new Date(time).toISOString().slice(0, 10)
  check(year >= 1901 && iso === [parts[1], String(month).padStart(2, '0'), String(date).padStart(2, '0')].join('-'), '日期无效或早于 1901 年')
  return time / 86400000 + 25569
}

function number(value, allowPercent = false) {
  if (typeof value === 'number') {
    check(Number.isFinite(value), '数值超出范围')
    return value
  }
  check(typeof value === 'string', '缺少数值或单元格为公式')
  const text = value.trim()
  const percent = allowPercent && text.endsWith('%')
  const raw = percent ? text.slice(0, -1) : text
  check(/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(raw), '数值格式无效')
  const parsed = Number(raw.replaceAll(',', ''))
  check(Number.isFinite(parsed), '数值超出范围')
  return percent ? parsed / 100 : parsed
}

function checkArchive(buffer) {
  return new Promise((resolve, reject) => {
    yauzl.fromBuffer(buffer, { lazyEntries: true }, (error, zip) => {
      if (error) return reject(error)
      let total = 0
      zip.on('error', reject)
      zip.on('end', resolve)
      zip.on('entry', entry => {
        total += entry.uncompressedSize
        if (total > 25 * 1024 * 1024) {
          zip.close()
          reject(new Error('XLSX 解压后超过 25 MB'))
          return
        }
        zip.readEntry()
      })
      if (zip.entryCount > 500) {
        zip.close()
        reject(new Error('XLSX 包含过多内部条目'))
        return
      }
      zip.readEntry()
    })
  })
}

async function readTable(file, sheetIndex, delimiter) {
  check(file, '请先上传数据文件')
  const ext = file.originalname.toLowerCase().split('.').pop()
  let rows
  let sheets = ['文本表格']
  let index = 0
  if (ext === 'xlsx') {
    await checkArchive(file.buffer)
    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.load(file.buffer)
    sheets = workbook.worksheets.map(sheet => sheet.name)
    index = Number(sheetIndex ?? 0)
    const sheet = workbook.worksheets[index]
    check(sheet, '请选择有效工作表')
    check(sheet.rowCount <= MAX_ROWS + 1 && sheet.columnCount <= MAX_COLS, '工作表最多支持 10,000 行数据、100 列')
    rows = Array.from({ length: sheet.rowCount }, (_, row) =>
      Array.from({ length: sheet.columnCount }, (_, col) => {
        const cell = sheet.getRow(row + 1).getCell(col + 1)
        const value = cell.value
        if (typeof value === 'number' && cell.numFmt === '@') return String(value)
        return value
      }))
  } else {
    check(['csv', 'txt', 'tsv'].includes(ext), '仅支持 XLSX、CSV、TXT、TSV')
    let source
    try {
      source = new TextDecoder('utf-8', { fatal: true }).decode(file.buffer)
    } catch {
      source = new TextDecoder('gb18030', { fatal: true }).decode(file.buffer)
    }
    const delimiters = { comma: ',', tab: '\t', semicolon: ';', pipe: '|' }
    const separator = delimiter && delimiter !== 'auto' ? delimiters[delimiter] :
      (ext === 'csv' ? ',' : ['\t', '|', ';', ','].find(char => source.split(/\r?\n/, 1)[0].includes(char)))
    check(separator, '无法识别分隔符，请手动选择')
    rows = parse(source, { delimiter: separator, bom: true, max_record_size: 65536 })
  }
  check(rows.length >= 2 && rows.length <= MAX_ROWS + 1, '请提供表头及 1 至 10,000 行数据')
  const [header, ...values] = rows
  check(header.length <= MAX_COLS, '最多支持 100 列')
  const columns = header.flatMap((value, i) => typeof value === 'string' && value.trim() ? [{
    id: 'c' + i, label: value.trim().slice(0, 120)
  }] : [])
  check(columns.length, '第一行须包含文本列名')
  const records = values.map((cells, i) => ({ row: i + 2, cells }))
    .filter(({ cells }) => cells.some(value => value != null && value !== ''))
  check(records.length, '表中没有数据行')
  return { columns, records, index, sheets, hash: sha256(file.buffer) }
}

function column(table, id, convert) {
  const entry = table.columns.find(item => item.id === id)
  check(entry, '请选择有效的数据列')
  return table.records.map(({ cells, row }) => {
    try {
      return convert(cells[Number(id.slice(1))])
    } catch (error) {
      throw new Error('源表第 ' + row + ' 行「' + entry.label + '」：' + error.message)
    }
  })
}

module.exports = { check, day, number, sha256, readTable, column }
