// Minimal HTTPS static server for the add-in (https://localhost:3000).
// Uses the trusted dev certificate installed by `npm run certs`.
const https = require("https");
const fs = require("fs");
const path = require("path");
const devCerts = require("office-addin-dev-certs");

const ROOT = path.resolve(__dirname, "..");
const PORT = 3000;
const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".xml": "application/xml",
  ".json": "application/json",
};

devCerts.getHttpsServerOptions().then((options) => {
  https
    .createServer(options, (req, res) => {
      const urlPath = decodeURIComponent(req.url.split("?")[0]);
      const file = path.normalize(path.join(ROOT, urlPath === "/" ? "/src/taskpane.html" : urlPath));
      if (!file.startsWith(ROOT)) {
        res.writeHead(403);
        return res.end();
      }
      fs.readFile(file, (err, data) => {
        if (err) {
          res.writeHead(404);
          return res.end("Not found");
        }
        res.writeHead(200, {
          "Content-Type": TYPES[path.extname(file)] || "application/octet-stream",
          "Cache-Control": "no-store",
        });
        res.end(data);
      });
    })
    .listen(PORT, () => console.log(`Serving add-in at https://localhost:${PORT}`));
});
