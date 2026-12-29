import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { execFile } from 'node:child_process'

const PORT = Number(process.env.PORT || 4242)

function convertDxfToDwg(dxfContent, baseName) {
  return new Promise((resolve, reject) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'myriad-dwg-'))
    const dxfPath = path.join(dir, `${baseName}.dxf`)
    const dwgPath = path.join(dir, `${baseName}.dwg`)
    fs.writeFileSync(dxfPath, dxfContent, 'utf8')

    execFile('dwgwrite', ['-y', '-o', dwgPath, dxfPath], { timeout: 30000 }, (err, stdout, stderr) => {
      try {
        if (err || !fs.existsSync(dwgPath)) {
          reject(new Error(`dwgwrite failed: ${err?.message || ''} ${stderr || stdout}`))
          return
        }
        const buf = fs.readFileSync(dwgPath)
        resolve(buf)
      } finally {
        try { fs.rmSync(dir, { recursive: true, force: true }) } catch {}
      }
    })
  })
}

const server = http.createServer((req, res) => {
  const origin = req.headers.origin
  res.setHeader('Access-Control-Allow-Origin', origin || '*')
  res.setHeader('Vary', 'Origin')
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Api-Key')
  res.setHeader('Access-Control-Max-Age', '86400')

  if (req.method === 'OPTIONS') {
    res.writeHead(204)
    res.end()
    return
  }

  if (req.method === 'GET' && req.url === '/health') {
    res.writeHead(200, { 'Content-Type': 'application/json' })
    res.end(JSON.stringify({ ok: true, autocad: true, engine: 'LibreDWG-Cloud' }))
    return
  }

  if (req.method === 'POST' && req.url === '/convert') {
    const chunks = []
    req.on('data', (c) => chunks.push(c))
    req.on('end', async () => {
      try {
        const body = JSON.parse(Buffer.concat(chunks).toString('utf8'))
        const dxf = String(body.dxf || '')
        const base = String(body.filename || 'Compactor_Layout').replace(/[^a-zA-Z0-9_-]+/g, '_') || 'Compactor_Layout'
        if (!dxf.includes('SECTION')) {
          res.writeHead(400, { 'Content-Type': 'application/json' })
          res.end(JSON.stringify({ error: 'Invalid DXF payload' }))
          return
        }
        const dwgBuf = await convertDxfToDwg(dxf, base)
        res.writeHead(200, {
          'Content-Type': 'application/acad',
          'Content-Disposition': `attachment; filename="${base}.dwg"`,
        })
        res.end(dwgBuf)
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'application/json' })
        res.end(JSON.stringify({ error: err instanceof Error ? err.message : String(err) }))
      }
    })
    return
  }

  res.writeHead(404)
  res.end('Not found')
})

server.listen(PORT, '0.0.0.0', () => {
  console.log(`Myriad Cloud DWG Converter listening on :${PORT}`)
})
