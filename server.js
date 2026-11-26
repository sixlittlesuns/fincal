const path = require('node:path')
const express = require('express')
const multer = require('multer')
const { readTable, sha256, check } = require('./data')
const { calculate, verify } = require('./engine')
const { propose, proposeFormula } = require('./planner')
const { compile, functions } = require('./formula')

const app = express()
const host = process.env.APP_HOST || '127.0.0.1'
const port = Number(process.env.PORT || 3000)
const maxFile = 5 * 1024 * 1024
const upload = multer({ storage: multer.memoryStorage(), limits: {
  fileSize: maxFile, files: 2, fields: 15, fieldSize: 8192, parts: 18
} })

app.disable('x-powered-by')
app.use((req, res, next) => {
  res.set({
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Content-Security-Policy': "default-src 'self'; frame-ancestors 'none'; object-src 'none'; base-uri 'none'; form-action 'self'",
    'Referrer-Policy': 'no-referrer'
  })
  const allowed = process.env.APP_ORIGIN ? [new URL(process.env.APP_ORIGIN)] :
    ['127.0.0.1', 'localhost'].map(name => new URL('http://' + name + ':' + port))
  if (!allowed.some(url => url.host === req.get('host') && (!req.get('origin') || url.origin === req.get('origin')))) {
    res.status(403).json({ error: '请求来源不匹配' })
    return
  }
  next()
})
app.use(express.static(path.join(__dirname, 'public')))
app.get('/example.csv', (req, res) => res.download(path.join(__dirname, 'examples/cashflows.csv')))
app.get('/api/config', (req, res) => res.json({ aiAvailable: Boolean(process.env.OPENAI_API_KEY) }))

const tableFrom = req => readTable(req.file, req.body.sheet, req.body.delimiter)
app.post('/api/inspect', upload.single('file'), async (req, res) => {
  const { columns, sheets, index, records, hash } = await tableFrom(req)
  res.json({ columns, sheets, index, rows: records.length, hash })
})
app.post('/api/plan', upload.single('file'), async (req, res) => {
  const { columns, hash, index } = await tableFrom(req)
  check(hash === req.body.expected_hash, '文件有变动，请重新读取表头')
  res.json({ ...await propose(req.body.question, columns), hash, index })
})
app.post('/api/formula-plan', upload.single('file'), async (req, res) => {
  const table = await tableFrom(req)
  check(table.hash === req.body.expected_hash, '文件有变动，请重新读取表头')
  const draft = await proposeFormula(req.body.question, table.columns, functions)
  if (draft.clarification) return res.json({ clarification: draft.clarification })
  const { refs } = compile(draft.formula, table)
  res.json({ formula: draft.formula, columns: refs.map(ref => ref.source.label) })
})
app.post('/api/calculate', upload.single('file'), async (req, res) => {
  const { action, expected_hash } = req.body
  const legal = action === 'lpr' || action === 'delay'
  const table = legal ? null : await tableFrom(req)
  if (table) {
    check(table.hash === expected_hash, '文件有变动，请重新读取表头')
    check(!action.startsWith('x') || req.body.amount !== req.body.date, '请选择不同的日期列和金额列')
  }
  res.json(await calculate(action, table, req.body))
})
app.post('/api/verify', upload.fields([{ name: 'manifest', maxCount: 1 }, { name: 'workbook', maxCount: 1 }]), (req, res) => {
  const manifest = req.files?.manifest?.[0]
  const workbook = req.files?.workbook?.[0]
  check(manifest && workbook, '请同时上传审计 JSON 与计算 XLSX')
  const { audit, signature } = JSON.parse(manifest.buffer.toString('utf8')) ?? {}
  const signature_valid = verify(audit, signature)
  const workbook_matches = signature_valid && sha256(workbook.buffer) === audit.workbook_hash
  res.json({ signature_valid, workbook_matches })
})
app.use((err, req, res, next) => {
  if (res.headersSent) return next(err)
  const message = err.code === 'LIMIT_FILE_SIZE' ? '单个文件不能超过 5 MB' : err.message
  res.status(400).json({ error: message || '请求未能处理' })
})

app.listen(port, host, () => console.log('金融计算器 http://' + host + ':' + port))
