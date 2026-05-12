import 'dotenv/config';
import express from 'express';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  analyzeImageWithGemini,
  excelBufferToText,
  exportWithExcelCom,
  extractPdfText,
  fileToBuffer,
  finalizeInvoice,
  mergeInvoices,
  parseInvoiceText,
  templateExists,
  validateForExport,
} from './invoice-engine.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');
const workspaceRoot = path.resolve(root, '..');
const app = express();
const port = Number(process.env.PORT || 4173);
const templatePath = fs.existsSync(path.join(root, 'invoice_output_1.xls'))
  ? path.join(root, 'invoice_output_1.xls')
  : path.join(workspaceRoot, 'invoice_output_1.xls');
const generatedDir = path.join(root, 'generated');
const scriptPath = path.join(__dirname, 'excel-fill.js');

app.use(express.json({ limit: '50mb' }));

app.get('/health', (_, res) => {
  res.json({
    ok: true,
    template: templateExists(templatePath),
    aiVision: Boolean(process.env.GEMINI_API_KEY),
  });
});

async function analyzeSources(body) {
  const options = { invoiceDate: body.invoiceDate, issueSequence: body.issueSequence };
  const invoices = [];
  const sourceStatuses = [];

  if (body.text?.trim()) {
    invoices.push(parseInvoiceText(body.text, options));
    sourceStatuses.push({ name: '입력 텍스트', status: '완료', method: 'local-text' });
  }

  for (const file of body.files || []) {
    try {
      const lowerName = String(file.name || '').toLowerCase();
      const buffer = fileToBuffer(file);
      if (/\.(xlsx|xls|csv)$/.test(lowerName) || /spreadsheet|excel|csv/.test(file.type || '')) {
        const text = lowerName.endsWith('.csv') ? buffer.toString('utf8') : excelBufferToText(buffer);
        invoices.push(parseInvoiceText(text, options));
        sourceStatuses.push({ name: file.name, status: '완료', method: 'local-excel' });
        continue;
      }

      if (lowerName.endsWith('.pdf') || file.type === 'application/pdf') {
        const text = extractPdfText(buffer);
        if (text.length > 80) {
          invoices.push(parseInvoiceText(text, options));
          sourceStatuses.push({ name: file.name, status: '완료', method: 'local-pdf-text' });
        } else {
          const invoice = await analyzeImageWithGemini(file, process.env.GEMINI_API_KEY);
          invoices.push(invoice);
          sourceStatuses.push({ name: file.name, status: '완료', method: 'ai-vision' });
        }
        continue;
      }

      if (/^image\//.test(file.type || '') || /\.(png|jpe?g|webp)$/i.test(lowerName)) {
        const invoice = await analyzeImageWithGemini(file, process.env.GEMINI_API_KEY);
        invoices.push(invoice);
        sourceStatuses.push({ name: file.name, status: '완료', method: 'ai-vision' });
        continue;
      }

      sourceStatuses.push({ name: file.name, status: '오류', error: '지원하지 않는 파일 형식' });
    } catch (error) {
      sourceStatuses.push({ name: file.name, status: '오류', error: error.message });
    }
  }

  if (!invoices.length) {
    throw new Error('분석할 텍스트 또는 파일이 없습니다.');
  }

  return {
    invoice: finalizeInvoice(mergeInvoices(invoices, options), options),
    sources: sourceStatuses,
  };
}

app.post('/api/analyze', async (req, res) => {
  try {
    res.json(await analyzeSources(req.body || {}));
  } catch (error) {
    res.status(400).json({ error: error.message });
  }
});

async function exportInvoice(body, kind) {
  const invoice = finalizeInvoice(body.invoice || (await analyzeSources(body)).invoice, body);
  validateForExport(invoice);
  await fsp.mkdir(generatedDir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[-:TZ.]/g, '').slice(0, 14);
  const xlsPath = path.join(generatedDir, `invoice_output_${stamp}.xls`);
  const pdfPath = kind === 'pdf' ? path.join(generatedDir, `invoice_output_${stamp}.pdf`) : '';
  await exportWithExcelCom({ payload: invoice, templatePath, outputPath: xlsPath, pdfPath, scriptPath });
  return kind === 'pdf' ? pdfPath : xlsPath;
}

app.post('/api/export/excel', async (req, res) => {
  try {
    const outputPath = await exportInvoice(req.body || {}, 'excel');
    res.download(outputPath, path.basename(outputPath));
  } catch (error) {
    res.status(400).json({ error: error.message });
  }
});

app.post('/api/export/pdf', async (req, res) => {
  try {
    const outputPath = await exportInvoice(req.body || {}, 'pdf');
    res.download(outputPath, path.basename(outputPath));
  } catch (error) {
    res.status(400).json({ error: error.message });
  }
});

app.post('/api/preview/pdf', async (req, res) => {
  try {
    const outputPath = await exportInvoice(req.body || {}, 'pdf');
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${path.basename(outputPath)}"`);
    res.sendFile(outputPath);
  } catch (error) {
    res.status(400).json({ error: error.message });
  }
});

app.use(express.static(path.join(root, 'dist')));
app.use(express.static(root));
app.get('*', (_, res) => {
  const distIndex = path.join(root, 'dist', 'index.html');
  const devIndex = path.join(root, 'index.html');
  res.sendFile(fs.existsSync(distIndex) ? distIndex : devIndex);
});

app.listen(port, '127.0.0.1', () => {
  console.log(`http://127.0.0.1:${port}`);
});
