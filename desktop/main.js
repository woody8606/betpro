// BET PRO pentru Windows: deschide botul intr-o fereastra proprie.
const { app, BrowserWindow, shell, Menu } = require("electron");
const path = require("path");

const APP_URL = "https://betpro-laamkrsjryitxjuadqeyn2.streamlit.app/?embed_options=light_theme";
const OK = ["streamlit.app", "streamlit.io", "streamlitusercontent.com"];

// laptopuri mai vechi: placa video poate bloca fereastra -> desenam fara accelerare
app.disableHardwareAcceleration();
app.commandLine.appendSwitch("no-sandbox");

function create() {
  const win = new BrowserWindow({
    width: 1280, height: 900, minWidth: 420, minHeight: 600,
    title: "BET PRO", backgroundColor: "#1F388C",
    icon: path.join(__dirname, "build", "icon.png"),
    autoHideMenuBar: true,
    webPreferences: { contextIsolation: true, sandbox: false },
    show: true,
  });
  Menu.setApplicationMenu(null);
  win.loadURL(APP_URL);
  win.on("page-title-updated", (e) => { e.preventDefault(); win.setTitle("BET PRO"); });

  const external = (url) => {
    try { const h = new URL(url).hostname; return !OK.some((d) => h.endsWith(d)); } catch { return false; }
  };
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (external(url)) { shell.openExternal(url); return { action: "deny" }; }
    return { action: "allow" };
  });
  win.webContents.on("will-navigate", (e, url) => {
    if (external(url)) { e.preventDefault(); shell.openExternal(url); }
  });
  win.webContents.on("did-fail-load", () => {
    win.loadURL("data:text/html;charset=utf-8," + encodeURIComponent(
      "<body style='background:#1F388C;color:#fff;font-family:Segoe UI,Arial;display:flex;align-items:center;" +
      "justify-content:center;height:100vh;text-align:center'><div><h1>⚽ BET PRO</h1>" +
      "<p>Fara internet sau botul doarme.</p><p><a style='color:#FFC928' href='" + APP_URL + "'>Incearca din nou</a></p></div></body>"));
  });
}

app.whenReady().then(create);
app.on("window-all-closed", () => app.quit());
