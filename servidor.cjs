const https = require("node:https");
const {readFile} = require("node:fs/promises");
const path = require("node:path");
const {getHttpsServerOptions} = require("office-addin-dev-certs");

const files = {
  "/index.html": "text/html; charset=utf-8",
  "/motor.js": "text/javascript; charset=utf-8",
  "/panel.js": "text/javascript; charset=utf-8",
  "/icon16.png": "image/png",
  "/icon32.png": "image/png",
  "/icon80.png": "image/png"
};

async function start() {
  const tls = await getHttpsServerOptions();
  https.createServer(tls, async (request,response) => {
    const route = request.url === "/" ? "/index.html" : request.url;
    if (!Object.hasOwn(files,route)) {
      response.writeHead(404).end();
      return;
    }
    try {
      const body = await readFile(path.join(__dirname,route.slice(1)));
      response.writeHead(200,{"Content-Type":files[route],"Cache-Control":"no-store"}).end(body);
    } catch {
      response.writeHead(500).end("No se pudo abrir el recurso.");
    }
  }).on("error", error => {
    console.error(error.message);
    process.exitCode = 1;
  }).listen(3000,"localhost",() => console.log("Panel disponible en https://localhost:3000 · Deja esta ventana abierta durante la prueba."));
}
start().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});

