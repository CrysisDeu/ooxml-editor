// A local desktop shell for the built playground. No HTTP server or Node access
// in the renderer. Serve only bundled, read-only resources on app://office.
const { app, BrowserWindow, net, protocol } = require("electron");
const path = require("node:path");
const { pathToFileURL } = require("node:url");
const root = path.resolve(__dirname, "../dist/pages");
protocol.registerSchemesAsPrivileged([{
  scheme: "app",
  privileges: { standard: true, secure: true, supportFetchAPI: true },
}]);
let mainWindow;
app.whenReady().then(async () => {
  protocol.handle("app", request => {
    const url = new URL(request.url);
    if (url.host !== "office" || request.method !== "GET") return new Response(null, { status: 403 });
    const file = path.resolve(root, "." + decodeURIComponent(url.pathname));
    if (!file.startsWith(root + path.sep)) return new Response(null, { status: 403 });
    return net.fetch(pathToFileURL(file).href);
  });
  mainWindow = new BrowserWindow({
    width: 1400, height: 940,
    webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false },
  });
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  mainWindow.webContents.on("will-navigate", (event, target) => {
    const url = new URL(target);
    if (url.protocol !== "app:" || url.host !== "office") event.preventDefault();
  });
  await mainWindow.loadURL("app://office/index.html");
});
app.on("window-all-closed", () => app.quit());
