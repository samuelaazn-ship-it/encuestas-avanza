const http = require("http");
const fs = require("fs");
const path = require("path");
const { execFile } = require("child_process");

const root = __dirname;
const port = Number(process.env.PORT || 8080);

const mime = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
};

function send(res, status, contentType, body) {
  res.writeHead(status, {
    "Content-Type": contentType,
    "Cache-Control": "no-store",
  });
  res.end(body);
}

function readProgress() {
  const scriptPath = path.join(root, "server.ps1").replace(/'/g, "''");
  const command = `[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false); & '${scriptPath}' -JsonOnly`;

  return new Promise((resolve, reject) => {
    execFile(
      "powershell",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
      { cwd: root, windowsHide: true, maxBuffer: 1024 * 1024 * 5 },
      (error, stdout, stderr) => {
        if (error) {
          reject(new Error(stderr || error.message));
          return;
        }
        resolve(stdout);
      }
    );
  });
}

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (url.pathname === "/api/progreso") {
      const json = await readProgress();
      send(res, 200, "application/json; charset=utf-8", json);
      return;
    }

    const requested = url.pathname === "/" ? "/index.html" : url.pathname;
    const filePath = path.resolve(root, `.${requested}`);
    if (!filePath.startsWith(root) || !fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
      send(res, 404, "text/plain; charset=utf-8", "No encontrado");
      return;
    }

    send(res, 200, mime[path.extname(filePath)] || "application/octet-stream", fs.readFileSync(filePath));
  } catch (error) {
    send(res, 500, "text/plain; charset=utf-8", error.message);
  }
});

server.listen(port, "127.0.0.1", () => {
  console.log(`Dashboard disponible en http://localhost:${port}/`);
});
