'use strict';
const { app, BrowserWindow, Menu, dialog, ipcMain, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const { loadWorkbook } = require('./loader');
const { matchItems } = require('../shared/match');

/** Состояние приложения в главном процессе. */
const ws = {
  A: null, // { file, model, products }
  B: null,
  win: null,
  pending: { A: null, B: null },
};

const MIME = {
  png: 'image/png',
  jpg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  emf: 'image/emf',
  wmf: 'image/wmf',
};

function createWindow() {
  ws.win = new BrowserWindow({
    width: 1480,
    height: 900,
    minWidth: 900,
    minHeight: 520,
    title: 'Сравнение прайсов',
    backgroundColor: '#f3f4f6',
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });
  ws.win.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
  // сравнение двух прайсов «в ширину»: по умолчанию — развёрнутое окно
  ws.win.once('ready-to-show', () => {
    ws.win.maximize();
    ws.win.show();
  });
  ws.win.on('closed', () => {
    ws.win = null;
  });
  // Внешние ссылки — в браузере, а не в приложении
  ws.win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });
}

function buildMenu() {
  const send = (action) => () => ws.win && ws.win.webContents.send('menu:action', action);
  const template = [
    {
      label: 'Файл',
      submenu: [
        { label: 'Открыть файл 1…', accelerator: 'CmdOrCtrl+1', click: send('open-a') },
        { label: 'Открыть файл 2…', accelerator: 'CmdOrCtrl+2', click: send('open-b') },
        { type: 'separator' },
        { label: 'Пересчитать совпадения', accelerator: 'F5', click: send('refresh') },
        { label: 'Экспорт в CSV…', accelerator: 'CmdOrCtrl+E', click: send('export') },
        { type: 'separator' },
        { role: 'quit', label: 'Выход' },
      ],
    },
    {
      label: 'Вид',
      submenu: [
        { role: 'reload', label: 'Перезагрузить' },
        { role: 'toggleDevTools', label: 'Инструменты разработчика' },
        { type: 'separator' },
        { role: 'resetZoom', label: 'Масштаб 100%' },
        { role: 'zoomIn', label: 'Увеличить' },
        { role: 'zoomOut', label: 'Уменьшить' },
        { role: 'togglefullscreen', label: 'Полный экран' },
      ],
    },
    {
      label: 'Справка',
      submenu: [
        {
          label: 'О программе',
          click: () => {
            dialog.showMessageBox(ws.win, {
              type: 'info',
              title: 'О программе',
              message: 'Сравнение прайсов',
              detail:
                `Версия ${app.getVersion()}\n\n` +
                'Сопоставление позиций двух прайс-листов Excel по названиям.\n' +
                'Поддерживаются форматы .xls и .xlsx.',
            });
          },
        },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

// ---------------------------------------------------------------------------
// IPC
// ---------------------------------------------------------------------------

ipcMain.handle('app:ready', async () => {
  // файлы из командной строки: app.exe file1.xls file2.xlsx
  const args = process.argv.slice(1).filter((a) => /\.(xls|xlsx)$/i.test(a) && fs.existsSync(a));
  return { preload: args.slice(0, 2) };
});

ipcMain.handle('pickFile', async (_e, _args) => {
  const res = await dialog.showOpenDialog(ws.win, {
    title: 'Выберите файл прайса',
    properties: ['openFile'],
    filters: [
      { name: 'Таблицы Excel', extensions: ['xls', 'xlsx', 'xlsm'] },
      { name: 'Все файлы', extensions: ['*'] },
    ],
  });
  if (res.canceled || !res.filePaths.length) return { ok: false, canceled: true };
  return { ok: true, path: res.filePaths[0] };
});

ipcMain.handle('openFile', async (_e, { path: filePath, side }) => {
  try {
    const stat = fs.statSync(filePath);
    const loaded = await loadWorkbook(filePath);
    const entry = {
      file: { path: filePath, name: path.basename(filePath), size: stat.size, mtime: stat.mtimeMs },
      model: loaded.model,
      products: loaded.products,
      images: loaded.images,
    };
    const key = side === 'B' ? 'B' : 'A';
    ws[key] = entry;
    return {
      ok: true,
      file: entry.file,
      model: entry.model,
      products: entry.products,
      // только размеры (без байтов): по ним таблица рисует фото «как в прайсе»
      imageSizes: (entry.images || []).map((im) => [im.w || 0, im.h || 0]),
    };
  } catch (err) {
    console.error(err);
    return { ok: false, error: err.message };
  }
});

function sideEntry(side) {
  return side === 'A' ? ws.A : ws.B;
}

ipcMain.handle('getImage', async (_e, { side, index }) => {
  const entry = sideEntry(side);
  if (!entry || !entry.images || !entry.images[index]) return { dataUrl: null };
  const img = entry.images[index];
  const mime = MIME[img.kind] || 'application/octet-stream';
  return { dataUrl: `data:${mime};base64,${Buffer.from(img.data).toString('base64')}` };
});

ipcMain.handle('match', async (_e, { threshold }) => {
  try {
    const t0 = Date.now();
    const itemsA = (ws.A ? ws.A.products : []).map((p, i) => ({ id: i, name: p.matchText || p.name }));
    const itemsB = (ws.B ? ws.B.products : []).map((p, i) => ({ id: i, name: p.matchText || p.name }));
    if (!itemsA.length || !itemsB.length) {
      return { ok: true, forward: [], backward: [], pairs: 0 };
    }
    const res = matchItems(itemsA, itemsB, threshold);
    const forward = [];
    for (const [key, arr] of res.forward) {
      forward.push({
        index: key,
        matches: arr.map((m) => ({ index: m.id, score: m.score })),
      });
    }
    const backward = [];
    for (const [key, arr] of res.backward) {
      backward.push({
        index: key,
        matches: arr.map((m) => ({ index: m.id, score: m.score })),
      });
    }
    const ms = Date.now() - t0;
    console.log(`[match] threshold=${threshold} pairs=${res.pairs} ms=${ms}`);
    return { ok: true, forward, backward, pairs: res.pairs, ms };
  } catch (err) {
    console.error(err);
    return { ok: false, error: err.message };
  }
});

ipcMain.handle('exportCsv', async (_e, { threshold }) => {
  try {
    const res = await dialog.showSaveDialog(ws.win, {
      title: 'Сохранить результат сравнения',
      defaultPath: 'сравнение.csv',
      filters: [{ name: 'CSV', extensions: ['csv'] }],
    });
    if (res.canceled || !res.filePath) return { ok: false, canceled: true };
    const itemsA = (ws.A ? ws.A.products : []).map((p, i) => ({ id: i, name: p.matchText || p.name }));
    const itemsB = (ws.B ? ws.B.products : []).map((p, i) => ({ id: i, name: p.matchText || p.name }));
    const m = matchItems(itemsA, itemsB, threshold);
    const lines = [];
    lines.push(['Файл 1', 'Лист 1', 'Строка 1', 'Товар 1', 'Файл 2', 'Лист 2', 'Строка 2', 'Товар 2', 'Совпадение, %'].map(csvCell).join(';'));
    for (const [key, arr] of m.forward) {
      const p = ws.A.products[key];
      for (const match of arr) {
        const q = ws.B.products[match.id];
        lines.push(
          [
            ws.A.file.name,
            ws.A.model.sheets[p.sheetIndex].name,
            p.row + 1,
            p.name,
            ws.B.file.name,
            ws.B.model.sheets[q.sheetIndex].name,
            q.row + 1,
            q.name,
            Math.round(match.score * 100),
          ]
            .map(csvCell)
            .join(';')
        );
      }
    }
    fs.writeFileSync(res.filePath, '\ufeff' + lines.join('\r\n'), 'utf8');
    return { ok: true, path: res.filePath };
  } catch (err) {
    console.error(err);
    return { ok: false, error: err.message };
  }
});

function csvCell(v) {
  const s = String(v === null || v === undefined ? '' : v);
  return /[;"\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

// ---------------------------------------------------------------------------
// Жизненный цикл
// ---------------------------------------------------------------------------

app.whenReady().then(() => {
  createWindow();
  buildMenu();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
