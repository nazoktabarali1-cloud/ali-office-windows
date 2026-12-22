const { app, BrowserWindow, Menu, shell, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');

let mainWindow = null;

function getRecentPath() {
  return path.join(app.getPath('userData'), 'recent-files.json');
}

function readRecent() {
  try {
    const p = getRecentPath();
    if (!fs.existsSync(p)) return [];
    const data = JSON.parse(fs.readFileSync(p, 'utf8'));
    return Array.isArray(data) ? data : [];
  } catch {
    return [];
  }
}

function pushRecent(filePath, type = 'doc') {
  if (!filePath) return;
  const list = readRecent().filter(item => item.path !== filePath);
  list.unshift({
    path: filePath,
    name: path.basename(filePath),
    type,
    openedAt: new Date().toISOString()
  });
  try {
    fs.writeFileSync(getRecentPath(), JSON.stringify(list.slice(0, 15), null, 2), 'utf8');
  } catch {}
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1320,
    height: 840,
    minWidth: 960,
    minHeight: 620,
    title: 'Ali Office',
    autoHideMenuBar: true,
    backgroundColor: '#f3f2f1',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: true
    }
  });

  Menu.setApplicationMenu(null);
  mainWindow.loadFile(path.join(__dirname, 'index.html'));

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

// ---------- IPC: Native Open / Save / Recent ----------
ipcMain.handle('dialog:openFile', async (_evt, filters) => {
  const res = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile'],
    filters: filters || [{ name: 'All Supported', extensions: ['docx', 'doc', 'xlsx', 'csv', 'pptx', 'json', 'pdf', 'html', 'txt'] }]
  });
  if (res.canceled || !res.filePaths.length) return null;
  const filePath = res.filePaths[0];
  const ext = path.extname(filePath).toLowerCase();
  const isBinary = ['.docx', '.xlsx', '.pptx', '.pdf'].includes(ext);
  const content = isBinary
    ? fs.readFileSync(filePath).toString('base64')
    : fs.readFileSync(filePath, 'utf8');
  pushRecent(filePath, ext.replace('.', ''));
  return { path: filePath, name: path.basename(filePath), ext, isBinary, content };
});

ipcMain.handle('dialog:saveFile', async (_evt, { defaultName, content, isBase64, filters, existingPath }) => {
  let targetPath = existingPath || null;
  if (!targetPath) {
    const res = await dialog.showSaveDialog(mainWindow, {
      defaultPath: defaultName || 'document.docx',
      filters: filters || [{ name: 'All Files', extensions: ['*'] }]
    });
    if (res.canceled || !res.filePath) return null;
    targetPath = res.filePath;
  }
  const data = isBase64 ? Buffer.from(content, 'base64') : content;
  fs.writeFileSync(targetPath, data);
  pushRecent(targetPath, path.extname(targetPath).replace('.', ''));
  return { path: targetPath, name: path.basename(targetPath) };
});

ipcMain.handle('recent:get', () => readRecent());

ipcMain.handle('recent:clear', () => {
  try {
    fs.writeFileSync(getRecentPath(), '[]', 'utf8');
  } catch {}
  return [];
});

// Export real DOCX from plain/paragraph lines
ipcMain.handle('export:docx', async (_evt, { defaultName, title, paragraphs, existingPath }) => {
  const { Document, Packer, Paragraph, HeadingLevel, TextRun } = require('docx');
  const children = [];
  if (title) {
    children.push(new Paragraph({ text: title, heading: HeadingLevel.HEADING_1 }));
  }
  (paragraphs || []).forEach(line => {
    children.push(new Paragraph({ children: [new TextRun(String(line))] }));
  });
  const doc = new Document({ sections: [{ children }] });
  const buffer = await Packer.toBuffer(doc);

  let targetPath = existingPath || null;
  if (!targetPath) {
    const res = await dialog.showSaveDialog(mainWindow, {
      defaultPath: defaultName || 'Document.docx',
      filters: [{ name: 'Word Document', extensions: ['docx'] }]
    });
    if (res.canceled || !res.filePath) return null;
    targetPath = res.filePath;
  }
  fs.writeFileSync(targetPath, buffer);
  pushRecent(targetPath, 'docx');
  return { path: targetPath, name: path.basename(targetPath) };
});

// Export real XLSX from 2D array rows
ipcMain.handle('export:xlsx', async (_evt, { defaultName, sheetName, rows, existingPath }) => {
  const XLSX = require('xlsx');
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows || []);
  XLSX.utils.book_append_sheet(wb, ws, (sheetName || 'Sheet1').slice(0, 31));
  const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

  let targetPath = existingPath || null;
  if (!targetPath) {
    const res = await dialog.showSaveDialog(mainWindow, {
      defaultPath: defaultName || 'Book1.xlsx',
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });
    if (res.canceled || !res.filePath) return null;
    targetPath = res.filePath;
  }
  fs.writeFileSync(targetPath, buffer);
  pushRecent(targetPath, 'xlsx');
  return { path: targetPath, name: path.basename(targetPath) };
});

// Export real PPTX from slides array
ipcMain.handle('export:pptx', async (_evt, { defaultName, slides, existingPath }) => {
  const PptxGenJS = require('pptxgenjs');
  const pptx = new PptxGenJS();
  (slides || []).forEach(s => {
    const slide = pptx.addSlide();
    if (s.bg && /^#[0-9a-fA-F]{6}$/.test(s.bg)) {
      slide.background = { color: s.bg.slice(1) };
    }
    const textColor = (s.textColor && /^#[0-9a-fA-F]{6}$/.test(s.textColor)) ? s.textColor.slice(1) : '111827';
    slide.addText(String(s.title || ''), { x: 0.6, y: 0.5, w: 8.8, h: 1.0, fontSize: 28, bold: true, color: textColor });
    slide.addText(String(s.bodyText || ''), { x: 0.6, y: 1.7, w: 8.8, h: 3.4, fontSize: 16, color: textColor });
    if (s.notes) slide.addNotes(String(s.notes));
  });

  const buffer = await pptx.write({ outputType: 'nodebuffer' });
  let targetPath = existingPath || null;
  if (!targetPath) {
    const res = await dialog.showSaveDialog(mainWindow, {
      defaultPath: defaultName || 'Presentation1.pptx',
      filters: [{ name: 'PowerPoint Presentation', extensions: ['pptx'] }]
    });
    if (res.canceled || !res.filePath) return null;
    targetPath = res.filePath;
  }
  fs.writeFileSync(targetPath, buffer);
  pushRecent(targetPath, 'pptx');
  return { path: targetPath, name: path.basename(targetPath) };
});

app.whenReady().then(() => {
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
