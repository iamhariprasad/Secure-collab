import fs from 'fs';
import path from 'path';

const keyPath = path.resolve(__dirname, '../server/key.pem');
const certPath = path.resolve(__dirname, '../server/cert.pem');
const hasCerts = fs.existsSync(keyPath) && fs.existsSync(certPath);

export default {
  server: {
    host: '0.0.0.0',
    port: 5173,
    https: hasCerts ? {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath)
    } : false
  }
}