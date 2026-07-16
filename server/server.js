const http    = require('http')
const https   = require('https')
const fs      = require('fs')
const path    = require('path')
const crypto  = require('crypto')
const { WebSocketServer } = require('ws')
const { setupWSConnection } = require('y-websocket/bin/utils')

const PORT = process.env.PORT || 3000
const HOST = '0.0.0.0'

const keyPath = path.join(__dirname, 'key.pem');
const certPath = path.join(__dirname, 'cert.pem');
// Render handles SSL termination natively and expects the app to run an HTTP server.
const isRender = process.env.RENDER;
const hasCerts = !isRender && fs.existsSync(keyPath) && fs.existsSync(certPath);

/* ─────────────────────────────────────────
   IN-MEMORY ROOM REGISTRY
   roomId → { creator, passwordHash, hasPassword, createdAt }
───────────────────────────────────────── */
const rooms = new Map()

function sha256 (str) {
  return crypto.createHash('sha256').update(str).digest('hex')
}

function parseBody (req) {
  return new Promise((resolve) => {
    let raw = ''
    req.on('data', c => { raw += c })
    req.on('end',  () => {
      try { resolve(JSON.parse(raw || '{}')) }
      catch { resolve({}) }
    })
  })
}

function json (res, code, body) {
  res.writeHead(code, { 'Content-Type': 'application/json' })
  res.end(JSON.stringify(body))
}

/* ─────────────────────────────────────────
   HTTP / HTTPS SERVER  (REST API)
───────────────────────────────────────── */
const handleRequest = async (req, res) => {
  // CORS — allow the Vite client on any port
  res.setHeader('Access-Control-Allow-Origin',  '*')
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type')

  if (req.method === 'OPTIONS') { res.writeHead(204); res.end(); return }

  const url = req.url.split('?')[0]

  // ── GET /health ──────────────────────────
  if (url === '/health' && req.method === 'GET') {
    return json(res, 200, {
      status: 'ok',
      rooms:  rooms.size,
      clients: wss?.clients?.size ?? 0,
      uptime: Math.floor(process.uptime())
    })
  }

  // ── GET /room/:id  →  room metadata ──────
  const getMatch = url.match(/^\/room\/([^/]+)$/)
  if (getMatch && req.method === 'GET') {
    const id   = decodeURIComponent(getMatch[1])
    const room = rooms.get(id)
    if (!room) return json(res, 404, { error: 'Room not found' })
    return json(res, 200, {
      exists:      true,
      hasPassword: room.hasPassword,
      creator:     room.creator,
      createdAt:   room.createdAt
    })
  }

  // ── POST /room/create ─────────────────────
  if (url === '/room/create' && req.method === 'POST') {
    const { roomId, creator, password } = await parseBody(req)
    if (!roomId?.trim() || !creator?.trim())
      return json(res, 400, { error: 'roomId and creator are required' })

    const id = roomId.trim().toLowerCase().replace(/\s+/g, '-')
    if (rooms.has(id))
      return json(res, 409, { error: 'Room already exists. Try a different name.' })

    rooms.set(id, {
      creator:      creator.trim(),
      passwordHash: password ? sha256(password + id) : null,
      hasPassword:  !!password,
      createdAt:    new Date().toISOString()
    })
    console.log(`[+] Room created: "${id}" by ${creator}${password ? ' 🔒' : ' 🌐'}`)
    return json(res, 201, { success: true, roomId: id })
  }

  // ── POST /room/join  →  validate password ─
  if (url === '/room/join' && req.method === 'POST') {
    const { roomId, password } = await parseBody(req)
    if (!roomId?.trim())
      return json(res, 400, { error: 'roomId is required' })

    const id   = roomId.trim().toLowerCase()
    const room = rooms.get(id)
    if (!room) return json(res, 404, { error: 'Room not found' })

    if (room.hasPassword) {
      if (!password || sha256(password + id) !== room.passwordHash)
        return json(res, 403, { error: 'Incorrect password' })
    }

    return json(res, 200, {
      success:     true,
      creator:     room.creator,
      hasPassword: room.hasPassword,
      createdAt:   room.createdAt
    })
  }

  // ── fallback ──────────────────────────────
  res.writeHead(200, { 'Content-Type': 'text/plain' })
  res.end('SecureCollab — Yjs WebSocket + REST server\n')
}

const server = hasCerts 
  ? https.createServer({ key: fs.readFileSync(keyPath), cert: fs.readFileSync(certPath) }, handleRequest)
  : http.createServer(handleRequest)

/* ─────────────────────────────────────────
   WEBSOCKET SERVER  (Yjs sync)
───────────────────────────────────────── */
const wss = new WebSocketServer({ server })

wss.on('connection', (ws, req) => {
  setupWSConnection(ws, req)
  console.log(`[ws] client connected  — total: ${wss.clients.size}`)
  ws.on('close', () => console.log(`[ws] client disconnected — total: ${wss.clients.size}`))
})

/* ─────────────────────────────────────────
   START
───────────────────────────────────────── */
server.listen(PORT, HOST, () => {
  const protocol = hasCerts ? 'https' : 'http';
  console.log(`\n✅  SecureCollab server ready`)
  console.log(`    ${protocol}://0.0.0.0:${PORT}  (REST API + Yjs WebSocket)`)
  console.log(`    Run 'ipconfig' to find your LAN IP\n`)
})