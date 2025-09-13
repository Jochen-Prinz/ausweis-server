// Minimal-Testserver (ohne zusätzliche Pakete)
const http = require('http');
const PORT = process.env.PORT || 3001;

http.createServer((req, res) => {
  res.writeHead(200, { 'Content-Type': 'text/plain' });
  res.end('OK\n');
}).listen(PORT, () => {
  console.log(`Listening on http://localhost:${PORT}`);
});
