const { app, BrowserWindow, ipcMain } = require('electron');
const { spawn } = require('child_process');
const path = require('path');

function createWindow() {
    const win = new BrowserWindow({
        width: 800,
        height: 600,
        webPreferences: {
            nodeIntegration: false,
            contextIsolation: true,
            preload: path.join(__dirname, 'preload.js')
        }
    });

    win.loadFile('index.html');
}
//console.log(app);
//console.log(app.getVersion());

app.whenReady().then(() => {
    createWindow();
});

// 監聽來自渲染進程的指令
ipcMain.on('run-word-action', (event, action) => {
    const ps = spawn('powershell.exe', [
        '-ExecutionPolicy', 'Bypass',
        '-File', path.join(__dirname, 'word_automation.ps1'),
        '-action', action
    ]);

    ps.stdout.on('data', (data) => {
        console.log(`stdout: ${data}`);
    });

    ps.stderr.on('data', (data) => {
        console.error(`stderr: ${data}`);
    });
});
