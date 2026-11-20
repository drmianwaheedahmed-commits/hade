import express from 'express';
import multer from 'multer';
import cors from 'cors';
import path from 'node:path';
import fs from 'node:fs/promises';
import os from 'node:os';
import { randomUUID } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { execFile } from 'node:child_process';
import sharp from 'sharp';
import { PDFDocument } from 'pdf-lib';
import archiver from 'archiver';
import { Document, Packer, Paragraph, ImageRun } from 'docx';
import ExcelJS from 'exceljs';
import pptxgen from 'pptxgenjs';
import { createWriteStream } from 'node:fs';

const execFileAsync = promisify(execFile);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = process.env.PORT || 10000;
const MAX_FILE_SIZE = Number(process.env.MAX_FILE_SIZE || 50 * 1024 * 1024);
const OUTPUT_DIR = process.env.OUTPUT_DIR || path.join(os.tmpdir(), 'document-converter-outputs');
await fs.mkdir(OUTPUT_DIR, { recursive: true });

const allowedOrigins = (process.env.FRONTEND_ORIGINS || '').split(',').map(s => s.trim()).filter(Boolean);
app.use(cors({ origin(origin, cb) { if (!origin || !allowedOrigins.length || allowedOrigins.includes(origin)) return cb(null, true); return cb(new Error('Origin not allowed by CORS')); } }));
app.use(express.json({ limit: '1mb' }));
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: MAX_FILE_SIZE, files: 10 } });

const extensions = { pdf: '.pdf', word: '.docx', excel: '.xlsx', powerpoint: '.pptx', html: '.html', jpg: '.jpg' };
const mimeTypes = { pdf: 'application/pdf', word: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', excel: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', powerpoint: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', html: 'text/html; charset=utf-8', jpg: 'image/jpeg', zip: 'application/zip' };
const typeByExt = { '.pdf': 'pdf', '.doc': 'word', '.docx': 'word', '.xls': 'excel', '.xlsx': 'excel', '.ppt': 'powerpoint', '.pptx': 'powerpoint', '.html': 'html', '.htm': 'html', '.jpg': 'jpg', '.jpeg': 'jpg', '.png': 'jpg', '.webp': 'jpg', '.tif': 'jpg', '.tiff': 'jpg' };
const outputTypes = new Map();

async function command(bin, args, options = {}) {
  try { return await execFileAsync(bin, args, { timeout: 120000, maxBuffer: 20 * 1024 * 1024, ...options }); }
  catch (e) { const detail = (e.stderr || e.message || '').toString().slice(0, 1200); throw new Error(`${bin} failed: ${detail}`); }
}
async function convertImagesToPdf(files, outPath, settings) {
  const pdf = await PDFDocument.create();
  const pageDims = (settings.pageSize || '').startsWith('Letter') ? [612, 792] : (settings.pageSize || '').startsWith('Legal') ? [612, 1008] : [595.28, 841.89];
  for (const file of files) {
    const jpg = await sharp(file.buffer).rotate().jpeg({ quality: settings.quality === 'low' ? 65 : settings.quality === 'medium' ? 82 : 94 }).toBuffer();
    const image = await pdf.embedJpg(jpg);
    const [pw, ph] = settings.orientation === 'landscape' ? [pageDims[1], pageDims[0]] : pageDims;
    const margin = settings.margin === 'big' ? 40 : settings.margin === 'small' ? 20 : 0;
    const scale = Math.min((pw - margin * 2) / image.width, (ph - margin * 2) / image.height);
    const w = image.width * scale, h = image.height * scale;
    const page = pdf.addPage([pw, ph]);
    page.drawImage(image, { x: (pw - w) / 2, y: (ph - h) / 2, width: w, height: h });
  }
  await fs.writeFile(outPath, await pdf.save());
}

async function imagesToWord(files, outPath) {
  const children = [];
  for (let i = 0; i < files.length; i++) {
    const image = await sharp(files[i].buffer).rotate().resize({ width: 600, height: 800, fit: 'inside' }).png().toBuffer();
    if (i) children.push(new Paragraph({ pageBreakBefore: true }));
    children.push(new Paragraph({ children: [new ImageRun({ data: image, transformation: { width: 520, height: 680 } })] }));
  }
  const doc = new Document({ sections: [{ children }] });
  await fs.writeFile(outPath, await Packer.toBuffer(doc));
}
async function imagesToExcel(files, outPath) {
  const workbook = new ExcelJS.Workbook(); const sheet = workbook.addWorksheet('Images');
  sheet.columns = [{ header: 'Image', key: 'image', width: 42 }, { header: 'Filename', key: 'filename', width: 36 }];
  let row = 2;
  for (const file of files) {
    const buffer = await sharp(file.buffer).rotate().resize({ width: 260, height: 180, fit: 'inside' }).png().toBuffer();
    const id = workbook.addImage({ buffer, extension: 'png' });
    sheet.addImage(id, { tl: { col: 0, row: row - 1 }, ext: { width: 240, height: 160 } });
    sheet.getCell(`B${row}`).value = file.originalname; sheet.getRow(row).height = 125; row += 9;
  }
  await workbook.xlsx.writeFile(outPath);
}
async function imagesToPowerPoint(files, outPath) {
  const pptx = new pptxgen(); pptx.layout = 'LAYOUT_WIDE';
  for (const file of files) {
    const slide = pptx.addSlide(); const data = 'data:image/jpeg;base64,' + (await sharp(file.buffer).rotate().jpeg().toBuffer()).toString('base64');
    slide.addImage({ data, x: 0.6, y: 0.4, w: 12.1, h: 6.7, sizing: 'contain' });
  }
  await pptx.writeFile({ fileName: outPath });
}

async function zipDirectory(dir, outPath) {
  await new Promise((resolve, reject) => {
    const output = createWriteStream(outPath); const archive = archiver('zip', { zlib: { level: 8 } });
    output.on('close', resolve); archive.on('error', reject); archive.pipe(output); archive.directory(dir, false); archive.finalize();
  });
}
async function libreOfficeConvert(inputPath, outputDir, targetExt, filter) {
  const args = ['-env:UserInstallation=file:///tmp/lo-' + randomUUID(), '--headless', '--convert-to', filter || targetExt.replace('.', ''), '--outdir', outputDir, inputPath];
  await command('libreoffice', args);
  const expected = path.join(outputDir, path.basename(inputPath, path.extname(inputPath)) + targetExt);
  try { await fs.access(expected); return expected; } catch { throw new Error(`The document engine did not produce ${targetExt}. This input/target combination may not be supported.`); }
}

app.get('/api/health', async (_req, res) => {
  let office = false, poppler = false;
  try { await command('libreoffice', ['--version']); office = true; } catch {}
  try { await command('pdftoppm', ['-v']); poppler = true; } catch {}
  res.json({ status: 'ok', service: 'document-converter-api', engines: { libreOffice: office, poppler } });
});

app.post('/api/convert', upload.array('files', 10), async (req, res) => {
  const workDir = path.join(os.tmpdir(), `converter-${randomUUID()}`);
  try {
    const { fromFormat, toFormat } = req.body;
    let settings = {};
    try { settings = JSON.parse(req.body.settings || '{}'); } catch { return res.status(400).json({ error: 'Invalid conversion settings.' }); }
    const files = req.files || [];
    if (!files.length) return res.status(400).json({ error: 'Please upload at least one file.' });
    if (!extensions[fromFormat] || !extensions[toFormat]) return res.status(400).json({ error: 'Unsupported file format.' });
    if (fromFormat === toFormat) return res.status(400).json({ error: 'Choose two different file formats.' });
    await fs.mkdir(workDir, { recursive: true });
    const inputs = [];
    for (let i = 0; i < files.length; i++) {
      const actual = typeByExt[path.extname(files[i].originalname).toLowerCase()];
      if (!actual || actual !== fromFormat) throw new Error(`File ${files[i].originalname} does not match the selected input format.`);
      const input = path.join(workDir, `${i + 1}${path.extname(files[i].originalname).toLowerCase()}`);
      await fs.writeFile(input, files[i].buffer); inputs.push(input);
    }
    let outputExt = extensions[toFormat];
    let outputName = `converted-${Date.now()}${outputExt}`;
    let outputPath = path.join(workDir, outputName);

    if (fromFormat === 'jpg' && toFormat === 'pdf') {
      await convertImagesToPdf(files, outputPath, settings);
    } else if (fromFormat === 'jpg' && toFormat === 'word') {
      await imagesToWord(files, outputPath);
    } else if (fromFormat === 'jpg' && toFormat === 'excel') {
      await imagesToExcel(files, outputPath);
    } else if (fromFormat === 'jpg' && toFormat === 'powerpoint') {
      await imagesToPowerPoint(files, outputPath);
    } else if (fromFormat === 'pdf' && toFormat === 'jpg') {
      const pagesDir = path.join(workDir, 'pages'); await fs.mkdir(pagesDir);
      await command('pdftoppm', ['-jpeg', '-r', settings.quality === 'low' ? '100' : settings.quality === 'medium' ? '150' : '200', inputs[0], path.join(pagesDir, 'page')]);
      const pages = (await fs.readdir(pagesDir)).filter(n => n.endsWith('.jpg'));
      if (!pages.length) throw new Error('No pages could be rendered from this PDF.');
      if (pages.length === 1) { outputPath = path.join(workDir, outputName); await fs.copyFile(path.join(pagesDir, pages[0]), outputPath); }
      else { outputExt = '.zip'; outputName = `converted-pages-${Date.now()}.zip`; outputPath = path.join(workDir, outputName); await zipDirectory(pagesDir, outputPath); }
    } else if (fromFormat === 'pdf' && toFormat === 'pdf') {
      const merged = await PDFDocument.create();
      for (const p of inputs) { const doc = await PDFDocument.load(await fs.readFile(p)); const copied = await merged.copyPages(doc, doc.getPageIndices()); copied.forEach(page => merged.addPage(page)); }
      await fs.writeFile(outputPath, await merged.save());
    } else {
      // Office and HTML conversions use LibreOffice's real document filters.
      if (inputs.length > 1 && !settings.mergeFiles && !['pdf', 'jpg'].includes(toFormat)) throw new Error('Please convert one source document at a time, or enable Merge files.');
      if (inputs.length > 1 && settings.mergeFiles && fromFormat !== 'jpg') throw new Error('Merging multiple files is supported for images to PDF and PDF files to PDF. Convert other documents one at a time.');
      const targetExt = extensions[toFormat];
      if (toFormat === 'jpg') {
        // Export office/HTML documents to PDF, then rasterize the first page.
        const pdfPath = await libreOfficeConvert(inputs[0], workDir, '.pdf', 'pdf');
        const pagesDir = path.join(workDir, 'rendered'); await fs.mkdir(pagesDir);
        await command('pdftoppm', ['-f', '1', '-l', '1', '-jpeg', '-r', '160', pdfPath, path.join(pagesDir, 'page')]);
        const page = (await fs.readdir(pagesDir)).find(n => n.endsWith('.jpg'));
        if (!page) throw new Error('Could not render the document as an image.');
        outputPath = path.join(workDir, `converted-${Date.now()}.jpg`); outputName = path.basename(outputPath); outputExt = '.jpg'; await fs.copyFile(path.join(pagesDir, page), outputPath);
      } else {
        const filter = toFormat === 'word' ? 'docx' : toFormat === 'excel' ? 'xlsx' : toFormat === 'powerpoint' ? 'pptx' : toFormat === 'html' ? 'html' : 'pdf';
        const converted = await libreOfficeConvert(inputs[0], workDir, targetExt, filter);
        outputPath = converted; outputName = path.basename(converted); outputExt = targetExt;
      }
    }
    const stat = await fs.stat(outputPath);
    if (!stat.size) throw new Error('Conversion produced an empty output file.');
    const storedName = `${randomUUID()}${outputExt}`;
    const storedPath = path.join(OUTPUT_DIR, storedName);
    await fs.copyFile(outputPath, storedPath);
    outputTypes.set(storedName, outputExt === '.zip' ? 'zip' : toFormat);
    res.json({ success: true, filename: storedName, downloadUrl: `${process.env.PUBLIC_API_URL || ''}/api/download/${storedName}`, size: stat.size });
  } catch (error) {
    console.error('Conversion error:', error);
    res.status(400).json({ error: error.message || 'Conversion failed.' });
  } finally {
    await fs.rm(workDir, { recursive: true, force: true }).catch(() => {});
  }
});

app.get('/api/download/:filename', async (req, res) => {
  const name = path.basename(req.params.filename);
  const filePath = path.join(OUTPUT_DIR, name);
  try {
    const stat = await fs.stat(filePath);
    const type = outputTypes.get(name) || (name.endsWith('.zip') ? 'zip' : Object.keys(extensions).find(k => extensions[k] === path.extname(name)) || 'pdf');
    res.setHeader('Content-Type', mimeTypes[type] || 'application/octet-stream');
    res.setHeader('Content-Disposition', `attachment; filename="${name}"`);
    res.setHeader('Content-Length', stat.size);
    res.sendFile(filePath);
  } catch { res.status(404).json({ error: 'This download has expired or does not exist. Please convert the file again.' }); }
});

app.use((err, _req, res, _next) => { console.error(err); res.status(err instanceof multer.MulterError ? 400 : 500).json({ error: err.message || 'Server error.' }); });
app.listen(PORT, '0.0.0.0', () => console.log(`Document Converter API listening on ${PORT}`));
