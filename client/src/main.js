import * as Y from 'yjs'
import { WebsocketProvider } from 'y-websocket'
import { Document as DocxDocument, Packer, Paragraph, TextRun } from 'docx'
import { saveAs } from 'file-saver'
import Quill from 'quill'
import QuillCursors from 'quill-cursors'
import QRCode from 'qrcode'
import { QuillBinding } from 'y-quill'

// Import Quill styles
import 'quill/dist/quill.snow.css'

Quill.register('modules/cursors', QuillCursors)

/* ─────────────────────────────────────────
   CONFIG
───────────────────────────────────────── */
const params       = new URLSearchParams(window.location.search)
const envServerUrl = import.meta.env.VITE_SERVER_URL

let SERVER_HTTP, SERVER_WS;

if (envServerUrl) {
  const base  = envServerUrl.replace(/\/$/, '');
  SERVER_HTTP = base;
  SERVER_WS   = base.replace(/^http/, 'ws');
} else {
  const serverHost   = params.get('server') || window.location.hostname;
  const isSecure     = window.location.protocol === 'https:';
  const protocolHttp = isSecure ? 'https' : 'http';
  const protocolWs   = isSecure ? 'wss' : 'ws';
  SERVER_HTTP = `${protocolHttp}://${serverHost}:3000`;
  SERVER_WS   = `${protocolWs}://${serverHost}:3000`;
}

async function downloadAsWord(text, filename = "Document.docx") {
  const lines = text.split('\n');
  const paragraphs = lines.map(line => new Paragraph({
    children: [new TextRun(line)]
  }));

  const doc = new DocxDocument({
    sections: [{
      properties: {},
      children: paragraphs
    }]
  });

  const blob = await Packer.toBlob(doc);
  saveAs(blob, filename);
}

async function renderRoomQr(targetId, inviteUrl, label = 'Room invite QR') {
  const qrImg = document.getElementById(targetId)
  if (!qrImg) return

  try {
    const qrDataUrl = await QRCode.toDataURL(inviteUrl, {
      width: 180,
      margin: 1,
      color: {
        dark: '#111827',
        light: '#ffffff'
      }
    })
    qrImg.src = qrDataUrl
    qrImg.alt = label
  } catch {
    const fallback = document.createElement('div')
    fallback.className = 'qr-fallback'
    fallback.textContent = 'Unable to generate QR code.'
    qrImg.replaceWith(fallback)
  }
}

const PALETTE = ['#818cf8', '#fb7185', '#2dd4bf', '#f59e0b', '#ef4444', '#a78bfa', '#38bdf8']
function randColor () { return PALETTE[Math.floor(Math.random() * PALETTE.length)] }

/* ─────────────────────────────────────────
   THEME SETUP
───────────────────────────────────────── */
function setupTheme() {
  const savedTheme = localStorage.getItem('secure-collab-theme')
  if (savedTheme) {
    document.documentElement.setAttribute('data-theme', savedTheme)
  } else if (window.matchMedia('(prefers-color-scheme: light)').matches) {
    // Note: Dark mode is default in CSS now, so we only override if Light is requested
    document.documentElement.setAttribute('data-theme', 'light')
  }

  window.matchMedia('(prefers-color-scheme: light)').addEventListener('change', e => {
    if (!localStorage.getItem('secure-collab-theme')) {
      document.documentElement.setAttribute('data-theme', e.matches ? 'light' : 'dark')
    }
  })
}

function appendThemeToggle() {
  if (document.getElementById('theme-toggle')) return
  const toggle = document.createElement('div')
  toggle.id = 'theme-toggle'
  toggle.title = 'Toggle Theme'
  toggle.innerHTML = `
    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">
      <path d="M12 2A10 10 0 002 12a10 10 0 0010 10 10 10 0 000-20zM12 20a8 8 0 010-16v16z"/>
    </svg>`
  
  toggle.onclick = () => {
    const root = document.documentElement
    // Fallback logic: if empty, defaults to dark. Wait, checking attribute directly:
    let currentTheme = root.getAttribute('data-theme')
    if (!currentTheme) {
      currentTheme = 'dark' // dark is default via :root in CSS
    }
    const newTheme = currentTheme === 'dark' ? 'light' : 'dark'
    root.setAttribute('data-theme', newTheme)
    localStorage.setItem('secure-collab-theme', newTheme)
  }
  document.body.appendChild(toggle)
}

function setBodyContent(html) {
  document.body.innerHTML = html
  appendThemeToggle()
}

/* ─────────────────────────────────────────
   ROUTER  — check URL hash, pick screen
───────────────────────────────────────── */
async function init () {
  setupTheme()
  const roomId = window.location.hash.substring(1)

  if (!roomId) {
    renderLanding()
    return
  }

  // Pre-fetched room meta for the join screen
  try {
    const res  = await fetch(`${SERVER_HTTP}/room/${encodeURIComponent(roomId)}`)
    if (!res.ok) {
      renderLanding({ prefillRoom: roomId })
      return
    }
    const meta = await res.json()
    renderJoin(roomId, meta)
  } catch {
    renderLanding({ prefillRoom: roomId, serverError: true })
  }
}

/* ═══════════════════════════════════════════
   SCREEN 1 — LANDING
   Create room  |  Join by code
═══════════════════════════════════════════ */
function renderLanding ({ prefillRoom = '', serverError = false } = {}) {
  document.title = 'SecureCollab — Start Collaborating'
  setBodyContent(`
    <div class="page-landing">

      <div class="landing-hero">
        <h1>SecureCollab</h1>
        <p class="hero-sub">Real-time distributed collaboration using Yjs CRDTs.</p>
        ${serverError ? `<div class="alert-banner">Could not reach server at <code>${SERVER_HTTP}</code>. Make sure it is running.</div>` : ''}
      </div>

      <div class="landing-cards">

        <!-- CREATE -->
        <div class="form-card" id="card-create">
          <div class="card-header">
            <div>
              <div class="card-title">Create a Room</div>
              <div class="card-sub">Start a new session and invite others</div>
            </div>
          </div>

          <div class="form-group">
            <label for="create-room">Room Name</label>
            <input id="create-room" class="field" type="text" placeholder="e.g. project-alpha" autocomplete="off" />
          </div>
          <div class="form-group">
            <label for="create-user">Your Name</label>
            <input id="create-user" class="field" type="text" placeholder="e.g. Alice" autocomplete="off" />
          </div>
          <div class="form-group">
            <label for="create-pass">
              Password <span class="label-opt">(optional — leave blank for public)</span>
            </label>
            <input id="create-pass" class="field" type="password" placeholder="Room password" />
          </div>

          <div id="create-error" class="form-error"></div>
          <button id="btn-create" class="btn btn-primary">Create Room</button>
        </div>

        <!-- JOIN BY CODE -->
        <div class="form-card" id="card-join">
          <div class="card-header">
            <div>
              <div class="card-title">Join by Code</div>
              <div class="card-sub">Already have a room name or link?</div>
            </div>
          </div>

          <div class="form-group">
            <label for="join-room">Room Name or Link</label>
            <input id="join-room" class="field" type="text"
              placeholder="e.g. project-alpha"
              value="${prefillRoom}"
              autocomplete="off" />
          </div>
          <div class="form-group">
            <label for="join-user">Your Name</label>
            <input id="join-user" class="field" type="text" placeholder="e.g. Bob" autocomplete="off" />
          </div>

          <div id="join-error" class="form-error"></div>
          <button id="btn-join-code" class="btn btn-secondary">Look Up Room</button>
        </div>

      </div>
    </div>
  `)

  /* CREATE handler */
  document.getElementById('btn-create').onclick = async () => {
    const roomRaw = document.getElementById('create-room').value.trim()
    const username = document.getElementById('create-user').value.trim()
    const password = document.getElementById('create-pass').value
    const errEl    = document.getElementById('create-error')
    errEl.textContent = ''

    if (!roomRaw) return (errEl.textContent = 'Room name is required.')
    if (!username) return (errEl.textContent = 'Your name is required.')

    const btn = document.getElementById('btn-create')
    btn.disabled = true
    btn.classList.add('loading')
    btn.innerHTML = '<span class="loading-spinner"></span> Creating'

    try {
      const res  = await fetch(`${SERVER_HTTP}/room/create`, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({ roomId: roomRaw, creator: username, password })
      })

      let data = {}
      try { data = await res.json() } catch {}

      if (!res.ok) {
        errEl.textContent = data.error || `Server error: ${res.status} ${res.statusText}`
        btn.disabled = false
        btn.classList.remove('loading')
        btn.textContent = 'Create Room'
        return
      }
      renderCreated(data.roomId, username, !!password)
    } catch (err) {
      errEl.textContent = `Error: ${err.message}`
      btn.disabled = false
      btn.classList.remove('loading')
      btn.textContent = 'Create Room'
    }
  }

  /* JOIN BY CODE handler */
  document.getElementById('btn-join-code').onclick = async () => {
    let roomInput  = document.getElementById('join-room').value.trim()
    const username = document.getElementById('join-user').value.trim()
    const errEl    = document.getElementById('join-error')
    errEl.textContent = ''

    // Accept full URLs too
    try {
      const u = new URL(roomInput)
      roomInput = u.hash.substring(1) || roomInput
    } catch {}
    const roomId = roomInput.toLowerCase().replace(/\\s+/g, '-')

    if (!roomId) return (errEl.textContent = 'Enter a room name or link.')
    if (!username) return (errEl.textContent = 'Your name is required.')

    const btn = document.getElementById('btn-join-code')
    btn.disabled = true
    btn.classList.add('loading')
    btn.innerHTML = '<span class="loading-spinner"></span> Looking up'

    try {
      const res  = await fetch(`${SERVER_HTTP}/room/${encodeURIComponent(roomId)}`)
      const data = await res.json()
      if (!res.ok) {
        errEl.textContent = data.error || 'Room not found.'
        btn.disabled = false
        btn.classList.remove('loading')
        btn.textContent = 'Look Up Room'
        return
      }
      window.location.hash = roomId
      renderJoin(roomId, data, username)
    } catch {
      errEl.textContent = 'Cannot reach server.'
      btn.disabled = false
      btn.classList.remove('loading')
      btn.textContent = 'Look Up Room'
    }
  }

  document.getElementById('create-room').focus()
}

/* ═══════════════════════════════════════════
   SCREEN 2 — CREATED  (share link)
═══════════════════════════════════════════ */
function renderCreated (roomId, username, hasPassword) {
  const shareUrl = `${window.location.origin}/#${roomId}`
  document.title = `Room "${roomId}" created — SecureCollab`
  window.location.hash = roomId

  setBodyContent(`
    <div class="page-created">
      <div class="created-card">
        <h2>Room Created</h2>
        <p class="created-sub">Share the link below with your collaborators.</p>

        <div class="room-pill animate-pill-pop ${hasPassword ? 'protected' : 'public'}">
          ${hasPassword ? 'Password Protected' : 'Public Room'}
          · <strong>#${roomId}</strong>
        </div>

        <div class="link-box">
          <span id="share-url" class="link-text">${shareUrl}</span>
          <button id="btn-copy" class="copy-btn" title="Copy link">
            <span id="copy-icon">Copy</span>
          </button>
        </div>
        <div class="qr-share-box">
          <img id="share-qr-created" class="share-qr" alt="Room invite QR code" />
          <div class="qr-caption">Scan to join this room instantly</div>
        </div>
        <div id="copy-msg" class="copy-msg"></div>

        <div class="created-meta">
          Created by <strong>${username}</strong> (you are the <span class="role-owner">Owner</span>)
        </div>

        <button id="btn-open-editor" class="btn btn-primary btn-wide">Open Editor</button>
        <button id="btn-back" class="btn btn-ghost">Back</button>
      </div>
    </div>
  `)

  document.getElementById('btn-copy').onclick = () => {
    navigator.clipboard.writeText(shareUrl).then(() => {
      document.getElementById('copy-icon').textContent = 'Copied'
      document.getElementById('copy-msg').textContent  = 'Link copied'
      setTimeout(() => {
        document.getElementById('copy-icon').textContent = 'Copy'
        document.getElementById('copy-msg').textContent  = ''
      }, 2000)
    })
  }

  document.getElementById('btn-open-editor').onclick = () => {
    renderEditor(roomId, username, 'owner')
  }

  document.getElementById('btn-back').onclick = () => {
    window.location.hash = ''
    renderLanding()
  }

  renderRoomQr('share-qr-created', shareUrl, `QR to join room ${roomId}`)
}

/* ═══════════════════════════════════════════
   SCREEN 3 — JOIN  (enter username / password)
═══════════════════════════════════════════ */
function renderJoin (roomId, meta, prefillUser = '') {
  document.title = `Join "${roomId}" — SecureCollab`

  const createdDate = meta.createdAt
    ? new Date(meta.createdAt).toLocaleString()
    : 'Unknown'

  setBodyContent(`
    <div class="page-join">
      <a class="back-link" id="btn-back-join">Back</a>

      <div class="join-card">
        <div class="join-card-header">
          <div>
            <div class="join-room-name">#${roomId}</div>
            <div class="join-room-meta">
              Created by <strong>${meta.creator}</strong> · ${createdDate}
            </div>
          </div>
        </div>

        <div class="join-divider"></div>

        <div class="form-group">
          <label for="join-username">Your Display Name</label>
          <input id="join-username" class="field" type="text"
            placeholder="e.g. Bob" value="${prefillUser}" autocomplete="off" />
        </div>

        ${meta.hasPassword ? `
          <div class="form-group">
            <label for="join-password">Room Password</label>
            <input id="join-password" class="field" type="password" placeholder="Enter room password" />
          </div>
        ` : ''}

        <div id="join-error" class="form-error"></div>
        <button id="btn-do-join" class="btn btn-primary btn-wide">
          Join Room
        </button>
      </div>
    </div>
  `)

  document.getElementById('btn-back-join').onclick = () => {
    window.location.hash = ''
    renderLanding()
  }

  const doJoin = async () => {
    const username = document.getElementById('join-username').value.trim()
    const password = meta.hasPassword
      ? document.getElementById('join-password').value
      : undefined
    const errEl = document.getElementById('join-error')
    errEl.textContent = ''

    if (!username) return (errEl.textContent = 'Your name is required.')
    if (meta.hasPassword && !password) return (errEl.textContent = 'Password is required.')

    const btn = document.getElementById('btn-do-join')
    btn.disabled = true
    btn.classList.add('loading')
    btn.innerHTML = '<span class="loading-spinner"></span> Validating'

    try {
      const res  = await fetch(`${SERVER_HTTP}/room/join`, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({ roomId, password })
      })

      let data = {}
      try { data = await res.json() } catch {}

      if (!res.ok) {
        errEl.textContent = data.error || `Server error: ${res.status} ${res.statusText}`
        btn.disabled = false
        btn.classList.remove('loading')
        btn.textContent = 'Join Room'
        return
      }
      renderEditor(roomId, username, 'member')
    } catch (err) {
      errEl.textContent = `Error: ${err.message}`
      btn.disabled = false
      btn.classList.remove('loading')
      btn.textContent = 'Join Room'
    }
  }

  document.getElementById('btn-do-join').onclick = doJoin
  document.getElementById('join-username').addEventListener('keydown', e => {
    if (e.key === 'Enter') doJoin()
  })
  document.getElementById('join-username').focus()
}

/* ═══════════════════════════════════════════
   SCREEN 4 — EDITOR
═══════════════════════════════════════════ */
function renderEditor (roomId, username, role) {
  document.title = `#${roomId} — SecureCollab`

  /* ── Yjs CRDT + WebSocket Provider ── */
  const ydoc  = new Y.Doc()
  const ytext = ydoc.getText('quill')
  const yCheckpoints = ydoc.getArray('checkpoints')
  const provider = new WebsocketProvider(SERVER_WS, roomId, ydoc)

  const myColor = randColor()
  provider.awareness.setLocalStateField('user', {
    name:  username,
    color: myColor,
    role
  })

  /* ── Render ── */
  setBodyContent(`
    <header>
      <div class="logo">
        SecureCollab
      </div>
      <div id="peers-row" style="flex: 1; display: flex; align-items: center; justify-content: center; overflow: hidden; padding: 0 10px;"></div>
      <div class="header-actions" style="display: flex; gap: 10px; align-items: center;">
        <button id="btn-checkpoint" class="btn btn-secondary btn-sm" title="Save Checkpoint">💾 Save Checkpoint</button>
        <button id="btn-export" class="btn btn-primary btn-sm" title="Export to Word">📄 Download .docx</button>
        <button id="btn-leave" class="btn-leave" title="Leave room">Leave</button>
      </div>
    </header>

    <div id="status-bar">
      <span class="dot connecting" id="status-dot"></span>
      <span id="status-text">Connecting...</span>
      <span id="room-label">
        #${roomId}
        <span class="role-badge ${role === 'owner' ? 'role-owner' : 'role-member'}">
          ${role === 'owner' ? 'Owner' : 'Member'}
        </span>
      </span>
      <span id="user-count">1 user</span>
    </div>

    <main>
      <div class="info-row">
        <div class="info-card">
          <div class="ic-title">Room</div>
          <div class="ic-value highlight">#${roomId}</div>
        </div>
        <div class="info-card">
          <div class="ic-title">You</div>
          <div class="ic-value" style="color:${myColor}">${username}</div>
        </div>
        <div class="info-card">
          <div class="ic-title">Share Link</div>
          <div class="ic-value share-link-mini" id="share-mini">
            ${window.location.origin}/#${roomId}
            <button class="copy-mini" id="copy-mini-btn" title="Copy">Copy</button>
          </div>
          <div class="share-qr-inline">
            <img id="share-qr-editor" class="share-qr small" alt="Room invite QR code" />
            <span class="qr-caption inline">Scan to join</span>
          </div>
        </div>
      </div>

      <div id="editor-layout" style="display:flex; gap: 1rem; align-items: stretch; margin-top: 1rem;">
        <div id="editor-wrap" style="flex:1; display:flex; flex-direction:column; min-width:0;">
          <div id="editor-label">
            Shared Document
            <span id="typing-indicator"></span>
          </div>
          <div id="editor-container" style="flex:1; background: var(--bg); display:flex; flex-direction:column; border: 1px solid var(--border); border-radius: 4px; overflow: hidden; min-height: 400px;">
            <div id="editor"></div>
          </div>
        </div>

        <div id="checkpoints-panel" style="width: 280px; background: var(--bg-card); border-radius: 8px; border: 1px solid var(--border); display: flex; flex-direction: column;">
          <div style="padding: 12px; border-bottom: 1px solid var(--border); font-weight: bold; font-size: 0.95rem; display: flex; justify-content: space-between; align-items: center;">
            Version History
            <span id="cp-count" style="font-size: 0.75rem; background: var(--bg); padding: 2px 6px; border-radius: 10px; color: var(--text-muted);">0</span>
          </div>
          <div id="checkpoints-list" style="flex: 1; min-height: 400px; max-height: calc(100vh - 250px); overflow-y: auto; padding: 12px; display: flex; flex-direction: column; gap: 10px;">
          </div>
        </div>
      </div>
    </main>

    <div id="footer">
      <span>Powered by Yjs CRDT + WebSocket replication</span>
      <span>Sync Protocol: <code>y-websocket</code> · Conflict Resolution: <code>CRDT</code></span>
    </div>
  `)

  /* ── Copy share link mini ── */
  document.getElementById('copy-mini-btn').onclick = () => {
    navigator.clipboard.writeText(`${window.location.origin}/#${roomId}`)
    const btn = document.getElementById('copy-mini-btn')
    btn.textContent = 'Copied'
    setTimeout(() => { btn.textContent = 'Copy' }, 1500)
  }

  renderRoomQr('share-qr-editor', `${window.location.origin}/#${roomId}`, `QR to join room ${roomId}`)

  /* ── Connection status ── */
  const statusDot  = document.getElementById('status-dot')
  const statusText = document.getElementById('status-text')

  provider.on('status', ({ status }) => {
    statusDot.className = 'dot ' + status
    
    // WOW Moment: Connection stabilized checkmark and pop
    if (status === 'connected') {
      statusDot.classList.add('animate-pop')
      setTimeout(() => statusDot.classList.remove('animate-pop'), 400)
      statusText.innerHTML = 'Connected <span class="status-checkmark show">✓</span>'
    } else {
      statusText.innerHTML = status === 'connecting' ? 'Connecting...' : 'Disconnected - retrying'
    }
  })

  /* ── Awareness — live user list ── */
  const userCountEl = document.getElementById('user-count')
  const peersRow    = document.getElementById('peers-row')
  const typingIndicatorEl = document.getElementById('typing-indicator')
  const seenClients = new Set()

  function renderPeers () {
    const states = provider.awareness.getStates()
    userCountEl.textContent = `${states.size} user${states.size !== 1 ? 's' : ''}`
    peersRow.innerHTML = ''
    
    states.forEach(({ user, typing }, cid) => {
      if (!user) return
      const av = document.createElement('div')
      av.className = 'peer-avatar'
      
      // WOW Moment: Expanding ring & initial glow on new peer join
      if (!seenClients.has(cid)) {
        seenClients.add(cid)
        av.classList.add('animate-join')
      }

      // WOW Moment: Typing indicator outine pulse
      if (typing) {
        av.classList.add('is-typing')
      }

      av.title = `${user.name}${user.role === 'owner' ? ' (Owner)' : ''}`
      av.innerHTML = `<span class="initials">${user.name.slice(0, 2).toUpperCase()}</span>`
      av.style.background = user.color || 'var(--accent)'
      
      if (user.role === 'owner') av.classList.add('peer-owner')
      peersRow.appendChild(av)
    })
  }

  function renderTypingIndicator () {
    const states = provider.awareness.getStates()
    const typers = []

    states.forEach(({ user, typing }, cid) => {
      if (!user || !typing) return
      typers.push(cid === provider.awareness.clientID ? 'You' : user.name)
    })

    if (!typers.length) {
      typingIndicatorEl.textContent = ''
      return
    }

    if (typers.length === 1) {
      typingIndicatorEl.textContent = `${typers[0]} ${typers[0] === 'You' ? 'are' : 'is'} typing...`
      return
    }

    if (typers.length === 2) {
      typingIndicatorEl.textContent = `${typers[0]} and ${typers[1]} are typing...`
      return
    }

    typingIndicatorEl.textContent = `${typers[0]}, ${typers[1]} +${typers.length - 2} typing...`
  }

  renderPeers()
  renderTypingIndicator()
  provider.awareness.on('change', () => {
    renderPeers()
    renderTypingIndicator()
  })

  /* ── Quill Integration  ── */
  const quill = new Quill('#editor', {
    modules: {
      cursors: true,
      toolbar: [
        [{ header: [1, 2, false] }],
        ['bold', 'italic', 'underline'],
        ['code-block']
      ],
      history: {
        userOnly: true
      }
    },
    placeholder: 'Start typing... changes sync in real-time across all connected devices.',
    theme: 'snow' 
  })

  // Bind Quill to Yjs
  const binding = new QuillBinding(ytext, quill, provider.awareness)

  let typingTimeout
  function updateTypingState (isTyping) {
    provider.awareness.setLocalStateField('typing', isTyping)
  }

  quill.on('text-change', (_delta, _oldDelta, source) => {
    if (source !== 'user') return

    updateTypingState(true)
    clearTimeout(typingTimeout)
    typingTimeout = setTimeout(() => updateTypingState(false), 1200)
  })

  quill.on('selection-change', (range, _oldRange, source) => {
    // Clear typing quickly if the user leaves the editor focus.
    if (source !== 'user' || range) return
    clearTimeout(typingTimeout)
    updateTypingState(false)
  })

  /* ── Leave room ── */
  document.getElementById('btn-leave').onclick = () => {
    clearTimeout(typingTimeout)
    updateTypingState(false)
    provider.destroy()
    ydoc.destroy()
    window.location.hash = ''
    renderLanding()
  }

  /* ── Checkpoints & Export Logic ── */
  document.getElementById('btn-export').onclick = () => {
    const btn = document.getElementById('btn-export');
    btn.textContent = '📄 Exporting...';
    downloadAsWord(ytext.toString(), `SecureCollab_${roomId}_Backup.docx`).then(() => {
      btn.textContent = '📄 Download .docx';
    }).catch(e => {
      btn.textContent = '📄 Error!';
      setTimeout(() => btn.textContent = '📄 Download .docx', 2000);
    });
  }

  document.getElementById('btn-checkpoint').onclick = () => {
    const val = ytext.toString().trim();
    if (!val) return; 
    const cp = {
      id: Date.now(),
      author: username,
      timestamp: new Date().toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'}) + ' ' + new Date().toLocaleDateString(),
      text: val
    }
    yCheckpoints.push([cp])
  }

  const cpList = document.getElementById('checkpoints-list')
  const cpCount = document.getElementById('cp-count')
  function renderCheckpoints() {
    cpList.innerHTML = '';
    const points = yCheckpoints.toArray();
    cpCount.textContent = points.length;
    
    if (points.length === 0) {
      cpList.innerHTML = '<div style="color: var(--text-muted); font-size: 0.85rem; text-align: center; margin-top: 20px;">No checkpoints yet.<br><br>Save a checkpoint to freeze a version for everyone to download later.</div>';
      return;
    }
    
    points.slice().reverse().forEach((cp, idx) => {
      const el = document.createElement('div')
      el.style.cssText = 'padding: 10px; border: 1px solid var(--border); border-radius: 6px; font-size: 0.85rem; background: var(--bg); transition: transform 0.2s;'
      el.innerHTML = `
        <div style="font-weight:bold; margin-bottom: 2px;">V${points.length - idx} · ${cp.author}</div>
        <div style="color:var(--text-muted); font-size:0.75rem; margin-bottom: 8px;">${cp.timestamp}</div>
        <button class="btn btn-secondary btn-sm cp-download-btn" style="width:100%; font-size:0.75rem; padding: 6px;">📥 Download Word Doc</button>
      `
      el.querySelector('.cp-download-btn').onclick = (e) => {
        const btn = e.target;
        btn.textContent = '📥 Exporting...';
        downloadAsWord(cp.text, `SecureCollab_${roomId}_V${points.length - idx}.docx`).then(() => {
          btn.textContent = '📥 Download Word Doc';
        });
      }
      cpList.appendChild(el)
    })
  }
  
  yCheckpoints.observe(() => renderCheckpoints());
  renderCheckpoints();

  console.log(`[secure-collab] Room: ${roomId} | You: ${username} (${role})`)
}

/* ─── Boot ─── */
init()