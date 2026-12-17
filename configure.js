#!/usr/bin/env node
// Usage: node configure.js https://your-host.example.com/path your-entra-client-id
// Fills in the host URL in manifest.xml and the client ID in config.js.
const fs = require('fs');
const path = require('path');

const [, , hostArg, clientId] = process.argv;
if (!hostArg || !clientId) {
  console.error('Usage: node configure.js <https-base-url> <client-id>');
  process.exit(1);
}
const host = hostArg.replace(/\/+$/, '');
if (!/^https:\/\/[^/\s]+/.test(host)) {
  console.error('The base URL must start with https://');
  process.exit(1);
}
if (!/^[0-9a-fA-F-]{36}$/.test(clientId)) {
  console.error('The client ID should be a GUID such as 11111111-2222-3333-4444-555555555555');
  process.exit(1);
}

const manifestPath = path.join(__dirname, 'manifest.xml');
const configPath = path.join(__dirname, 'config.js');

const manifest = fs.readFileSync(manifestPath, 'utf8');
if (!manifest.includes('https://YOUR-HOST')) {
  console.error('manifest.xml no longer contains the https://YOUR-HOST placeholder. Restore it from the original download first.');
  process.exit(1);
}
fs.writeFileSync(manifestPath, manifest.split('https://YOUR-HOST').join(host));

const config = fs.readFileSync(configPath, 'utf8');
fs.writeFileSync(configPath, config.replace(/clientId: '[^']*'/, "clientId: '" + clientId + "'"));

console.log('Done.');
console.log('  Host:      ' + host);
console.log('  Client ID: ' + clientId);
console.log('  Redirect URI to register in Entra (Single-page application): ' + host + '/auth.html');
