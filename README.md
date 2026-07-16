# SecureCollab 🔐

A real-time collaborative document editor built with Yjs, WebSocket, and Quill. Multiple users can edit documents simultaneously with live cursor tracking and instant synchronization.

**🚀 Live Demo:**
- **Frontend**: https://secure-collab.vercel.app/
- **Backend API**: https://secure-collab-backend.onrender.com

![License](https://img.shields.io/badge/license-ISC-blue)
![Node.js](https://img.shields.io/badge/node.js-v18+-green)

---

## ✨ Features

- **Real-Time Collaboration** - Multiple users editing simultaneously
- **Live Cursor Tracking** - See where collaborators are typing
- **Password-Protected Rooms** - Optional room protection
- **Rich Text Editing** - Powered by Quill
- **Document Export** - Export to Word (.docx)
- **CRDT Sync** - Yjs for conflict-free data synchronization

---

## 🛠️ Tech Stack

**Client:** Vite, Quill, Yjs, y-websocket, quill-cursors, docx
**Server:** Node.js, ws, y-websocket

---

## 📋 Prerequisites

- Node.js v18.0+
- npm v9.0+

---

## ⚙️ Installation

```bash
# Clone the repository
git clone https://github.com/yourusername/secure-collab.git
cd secure-collab

# Install server dependencies
cd server && npm install

# Install client dependencies
cd ../client && npm install
```

---

## 🚀 Running Locally

### Single Laptop Setup

**Terminal 1 - Start Server:**
```bash
cd server
npm start
```
Server runs on `http://localhost:3000`

**Terminal 2 - Start Client:**
```bash
cd client
npm run dev
```
Client runs on `http://localhost:5173`

Open `http://localhost:5173` in your browser.

### Multiple Laptops on Same Network

To collaborate between different laptops, run the server on one laptop and connect clients from other laptops to it.

**On Laptop A (Server):**

1. Find your local IP address:
   - **Windows**: `ipconfig` (look for IPv4 Address, e.g., `192.168.x.x`)
   - **Mac/Linux**: `ifconfig` or `hostname -I`

2. Start the server:
   ```bash
   cd server
   npm start
   ```
   Server runs on `http://0.0.0.0:3000`

**On Laptop B, C, etc. (Clients):**

1. Update the client configuration. In `client/src/main.js`, modify the server detection:
   ```javascript
   // Replace Laptop A's actual IP address
   const serverHost = 'LAPTOP_A_IP_ADDRESS';  // e.g., '192.168.1.100'
   ```
   
   Or run with URL parameter:
   ```bash
   # Access from browser using Laptop A's IP
   http://LAPTOP_A_IP_ADDRESS:5173?server=LAPTOP_A_IP_ADDRESS
   ```

2. Start the client:
   ```bash
   cd client
   npm run dev
   ```
   Open `http://localhost:5173?server=LAPTOP_A_IP_ADDRESS` in your browser.

**Example:**
- Laptop A IP: `192.168.1.100`
- From Laptop B, open: `http://localhost:5173?server=192.168.1.100`
- This connects to Laptop A's server at `ws://192.168.1.100:3000`

---

## 🔨 Building for Production

```bash
cd client
npm run build  # Output: client/dist/
```

---

## 🌐 API Endpoints

### Health Check
```
GET /health
```

### Create a Room
```
POST /room/create
{ "roomId": "doc-name", "creator": "Name", "password": "optional" }
```

### Get Room Info
```
GET /room/doc-name
```

### Join a Room
```
POST /room/join
{ "roomId": "doc-name", "password": "optional" }
```

---

## 📂 Project Structure

```
secure-collab/
├── client/                 # Vite + Quill frontend
│   ├── src/
│   │   ├── main.js        # Entry point
│   │   ├── counter.js
│   │   └── style.css
│   ├── vite.config.js
│   └── package.json
├── server/                 # Node.js backend
│   ├── server.js          # Main server
│   └── package.json
└── README.md
```

---

## 👥 Collaborators

- [@Ganugapati Sai Sowmya](https://github.com/GanugapatiSaiSowmya)
- [@Lohitha212006](https://github.com/Lohitha212006)

---

**Made for Distributed Systems** | April 2026
