import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn } from 'node:child_process'

const PORT = Number(process.env.ACAD_BRIDGE_PORT || 4242)
const HOST = '127.0.0.1'

function findAccoreConsole() {
  const candidates = [
    process.env.ACORECONSOLE_PATH,
    'C:\\Program Files\\Autodesk\\AutoCAD 2024\\accoreconsole.exe',
    'C:\\Program Files\\Autodesk\\AutoCAD 2025\\accoreconsole.exe',
    'C:\\Program Files\\Autodesk\\AutoCAD 2026\\accoreconsole.exe',
    'C:\\Program Files\\Autodesk\\AutoCAD 2023\\accoreconsole.exe',
  ].filter(Boolean)

  for (const p of candidates) {
    if (fs.existsSync(p)) return p
  }
  const adeskRoot = 'C:\\Program Files\\Autodesk'
  if (fs.existsSync(adeskRoot)) {
    for (const dir of fs.readdirSync(adeskRoot)) {
      if (dir.startsWith('AutoCAD')) {
        const exe = path.join(adeskRoot, dir, 'accoreconsole.exe')
        if (fs.existsSync(exe)) return exe
      }
    }
  }
  return null
}

function buildConvertScript({ dwgPath, pdfPath, format }) {
  const lines = ['_FILEDIA 0', '_ZOOM _E']
  if (format === 'dwg' || format === 'both') {
    lines.push('_SAVEAS', '2018', `"${dwgPath}"`)
  }
  if (format === 'pdf' || format === 'both') {
    lines.push(
      '_-PLOT',
      'Y',
      'Model',
      'DWG To PDF.pc3',
      'ISO full bleed A3 (420.00 x 297.00 MM)',
      'Millimeters',
      'Landscape',
      'No',
      'Extents',
      'Fit',
      'Center',
      'Yes',
      'acad.ctb',
      'Yes',
      'A',
      `"${pdfPath}"`,
      'N',
      'Y',
    )
  }
  lines.push('_QUIT', 'Y', '')
  return lines.join('\r\n')
}

function runAccoreConvert(exePath, dxfContent, safeBase, format) {
  return new Promise((resolve, reject) => {
    const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'myriad-acad-'))
    const dxfPath = path.join(workDir, `${safeBase}.dxf`)
    const dwgPath = path.join(workDir, `${safeBase}.dwg`)
    const pdfPath = path.join(workDir, `${safeBase}.pdf`)
    const scrPath = path.join(workDir, 'convert.scr')

    fs.writeFileSync(dxfPath, dxfContent, 'utf8')
    fs.writeFileSync(scrPath, buildConvertScript({ dwgPath, pdfPath, format }), 'ascii')

    const child = spawn(exePath, ['/i', dxfPath, '/s', scrPath, '/l', 'en-US'], {
      cwd: workDir,
      windowsHide: true,
    })

    let stdout = ''
    let stderr = ''
    const timer = setTimeout(() => {
      try { child.kill('SIGKILL') } catch {}
      reject(new Error('AutoCAD 2024 conversion timed out after 90s'))
    }, 90000)

    child.stdout.on('data', (c) => { stdout += c.toString() })
    child.stderr.on('data', (c) => { stderr += c.toString() })
    child.on('error', (err) => {
      clearTimeout(timer)
      try { fs.rmSync(workDir, { recursive: true, force: true }) } catch {}
      reject(err)
    })

    child.on('close', (code) => {
      clearTimeout(timer)
      try {
        const targetPath = format === 'pdf' ? pdfPath : dwgPath
        if (!fs.existsSync(targetPath)) {
          const tail = (stdout + '\n' + stderr).slice(-600)
          reject(new Error(`AutoCAD exited (${code}) without creating output.\n${tail}`))
          return
        }
        const buf = fs.readFileSync(targetPath)
        resolve({ buffer: buf, ext: format === 'pdf' ? 'pdf' : 'dwg', code })
      } catch (err) {
        reject(err)
      } finally {
        try { fs.rmSync(workDir, { recursive: true, force: true }) } catch {}
      }
    })
  })
}

const server = http.createServer(async (req, res) => {
  const origin = req.headers.origin
  res.setHeader('Access-Control-Allow-Origin', origin || '*')
  res.setHeader('Vary', 'Origin')
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Api-Key, Access-Control-Request-Private-Network')
  res.setHeader('Access-Control-Allow-Private-Network', 'true')
  res.setHeader('Access-Control-Max-Age', '86400')

  if (req.method === 'OPTIONS') {
    res.writeHead(204)
    res.end()
    return
  }

  const acadExe = findAccoreConsole()

  if (req.method === 'GET' && req.url === '/health') {
    res.writeHead(200, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({
        ok: Boolean(acadExe),
        autocad: Boolean(acadExe),
        version: acadExe ? path.basename(path.dirname(acadExe)) : null,
        exe: acadExe,
      }),
    )
    return
  }

  if (req.method === 'POST' && req.url === '/convert') {
    if (!acadExe) {
      res.writeHead(500, { 'Content-Type': 'application/json' })
      res.end(JSON.stringify({ error: 'AutoCAD accoreconsole.exe not found on this Windows PC.' }))
      return
    }
    const chunks = []
    req.on('data', (c) => chunks.push(c))
    req.on('end', async () => {
      try {
        const body = JSON.parse(Buffer.concat(chunks).toString('utf8'))
        const dxf = String(body.dxf || '')
        const format = body.format === 'pdf' ? 'pdf' : 'dwg'
        const rawBase = String(body.filename || 'Compactor_Layout').replace(/[^a-zA-Z0-9_-]+/g, '_').replace(/^_+|_+$/g, '') || 'Compactor_Layout'
        if (!dxf.includes('SECTION')) {
          res.writeHead(400, { 'Content-Type': 'application/json' })
          res.end(JSON.stringify({ error: 'Invalid DXF payload.' }))
          return
        }
        const result = await runAccoreConvert(acadExe, dxf, rawBase, format)
        res.writeHead(200, {
          'Content-Type': format === 'pdf' ? 'application/pdf' : 'application/acad',
          'Content-Disposition': `attachment; filename="${rawBase}.${result.ext}"`,
        })
        res.end(result.buffer)
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'application/json' })
        res.end(JSON.stringify({ error: err instanceof Error ? err.message : String(err) }))
      }
    })
    return
  }

  res.writeHead(404, { 'Content-Type': 'application/json' })
  res.end(JSON.stringify({ error: 'Not found' }))
})

server.listen(PORT, HOST, () => {
  const exe = findAccoreConsole()
  console.log(`====================================================================`)
  console.log(` Myriad AutoCAD 2024 Bridge listening at http://${HOST}:${PORT}`)
  console.log(` AutoCAD Engine: ${exe || 'NOT FOUND (install AutoCAD 2024)'}`)
  console.log(` Keep this window open while clicking "Download .DWG" on the site.`)
  console.log(`====================================================================`)
})
