import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import XLSX from 'xlsx';
import { GoogleGenAI, Type } from '@google/genai';

export const MAX_TEMPLATE_LINES = 22;

export function pad2(value) {
  return String(value).padStart(2, '0');
}

export function todayText() {
  const now = new Date();
  return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
}

export function compactDate(value) {
  return String(value || '').replace(/[^\d]/g, '');
}

export function toDashedDate(raw) {
  const value = String(raw || '').trim();
  if (!value) return '';
  const compact = compactDate(value);
  if (compact.length === 8) return `${compact.slice(0, 4)}-${compact.slice(4, 6)}-${compact.slice(6, 8)}`;
  if (compact.length === 6) return `20${compact.slice(0, 2)}-${compact.slice(2, 4)}-${compact.slice(4, 6)}`;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  return value.replace(/[./]/g, '-').replace(/-+$/g, '').trim();
}

export function formatMoney(value) {
  if (value === '' || value === null || value === undefined) return '';
  const number = Number(value);
  return Number.isFinite(number) ? number.toLocaleString('ko-KR') : '';
}

function normalizeWhitespace(value) {
  return String(value || '').replace(/\u3000/g, ' ').replace(/\r/g, '');
}

function extractValue(text, patterns) {
  for (const pattern of patterns) {
    const match = text.match(pattern);
    if (match?.[1]) return String(match[1]).trim();
  }
  return '';
}

function normalizeName(name) {
  const raw = String(name || '').trim();
  if (!raw) return '[정보 없음]';
  if (/님$/.test(raw)) return raw;
  if (/(대리|과장|차장|부장|이사|상무|전무|대표)\s*$/.test(raw)) return `${raw}님`;
  return raw;
}

function parseMoneyToken(token) {
  const cleaned = String(token || '').trim();
  if (!cleaned || !/^[-]?[\d,]+(?:\.\d+)?$/.test(cleaned)) return null;
  return Number(cleaned.replace(/,/g, ''));
}

function isLikelyDeliveryDate(token) {
  const value = String(token || '').trim();
  if (!/^\d{6}$/.test(value)) return false;
  const month = Number(value.slice(2, 4));
  const day = Number(value.slice(4, 6));
  return month >= 1 && month <= 12 && day >= 1 && day <= 31;
}

function between(text, startRegex, endRegex) {
  const startMatch = text.match(startRegex);
  if (!startMatch) return '';
  const startIndex = startMatch.index + startMatch[0].length;
  const sliced = text.slice(startIndex);
  const endMatch = sliced.match(endRegex);
  return endMatch ? sliced.slice(0, endMatch.index) : sliced;
}

function parseGroupedItems(sectionText) {
  const lines = normalizeWhitespace(sectionText).split('\n');
  const grouped = [];
  let headerTitle = '';
  let current = null;
  let seenItemHeader = false;

  for (const sourceLine of lines) {
    const line = sourceLine.trimEnd();
    if (!line.trim()) continue;
    if (/^NO\./i.test(line) || /I\s*T\s*E\s*M/i.test(line)) {
      seenItemHeader = true;
      continue;
    }
    if (!seenItemHeader) continue;
    if (/^총\s*수주\s*금액/.test(line)) continue;
    const tokens = line.split('\t').map((token) => token.trim()).filter(Boolean);
    if (!tokens.length) continue;

    if (/^\d+$/.test(tokens[0])) {
      if (current) grouped.push(current);
      current = { tokens: [...tokens], notes: [] };
      continue;
    }

    if (!current && !headerTitle) {
      headerTitle = tokens[0];
      continue;
    }

    if (current) current.notes.push(tokens.join(' '));
  }

  if (current) grouped.push(current);
  return { headerTitle, grouped };
}

function convertItemTokens(group) {
  const tokens = group.tokens;
  const tail = tokens.slice(2);
  let amountIndex = -1;
  for (let i = tail.length - 1; i >= 0; i -= 1) {
    if (parseMoneyToken(tail[i]) !== null) {
      amountIndex = i;
      break;
    }
  }
  const amount = amountIndex >= 0 ? parseMoneyToken(tail[amountIndex]) : 0;

  let unitIndex = -1;
  for (let i = amountIndex - 1; i >= 0; i -= 1) {
    if (parseMoneyToken(tail[i]) !== null) {
      unitIndex = i;
      break;
    }
  }

  let qtyIndex = -1;
  const qtySearchEnd = unitIndex >= 0 ? unitIndex : amountIndex;
  for (let i = qtySearchEnd - 1; i >= 0; i -= 1) {
    if (/^\d+(?:\.\d+)?$/.test(tail[i]) && tail[i].length <= 6 && !isLikelyDeliveryDate(tail[i])) {
      qtyIndex = i;
      break;
    }
  }

  const consumed = new Set([amountIndex, unitIndex, qtyIndex]);
  tail.forEach((token, index) => {
    if (isLikelyDeliveryDate(token)) consumed.add(index);
  });
  const spec = tail.filter((_, index) => !consumed.has(index)).join(' ').replace(/\s+/g, ' ').trim();

  return {
    no: tokens[0],
    name: tokens[1] || '[정보 없음]',
    spec,
    qty: qtyIndex >= 0 ? Number(tail[qtyIndex]) : null,
    unitPrice: unitIndex >= 0 ? parseMoneyToken(tail[unitIndex]) : null,
    amount: Number.isFinite(amount) ? amount : 0,
    note: (group.notes || []).join('\n'),
  };
}

function parseSimpleItems(text) {
  const lines = normalizeWhitespace(text).split('\n').map((line) => line.trim()).filter(Boolean);
  const items = [];
  for (const line of lines) {
    const match = line.match(/^(?:\d+[.)-]?\s*)?(.+?)\s+(?:(\d+(?:\.\d+)?)\s*(?:EA|PCS|개|수량|SET)?\s*(?:x|X|\*)\s*)?([\d,]+)\s*(?:원)?$/i);
    if (!match) continue;
    const name = match[1].trim();
    const qty = match[2] ? Number(match[2]) : 1;
    const unitPrice = parseMoneyToken(match[3]);
    if (!name || !unitPrice) continue;
    items.push({
      no: String(items.length + 1),
      name,
      spec: '',
      qty,
      unitPrice,
      amount: qty * unitPrice,
    });
  }
  return items;
}

function extractItemNote(item) {
  const directNote = String(item.note || '').trim();
  const spec = String(item.spec || '').trim();
  const parts = [];
  if (spec.includes('/') && /포함/.test(spec)) {
    parts.push(spec.split('/').slice(1).join('/').trim().replace(/^[-\s]+/, ''));
  } else if (/[가-힣]/.test(spec) || (/(포함|공급|ASS[`'’]Y)/i.test(spec) && /[가-힣A-Za-z]/.test(spec))) {
    parts.push(spec);
  }
  if (directNote) parts.push(directNote);
  return parts.join('\n');
}

function splitTemplateNote(note) {
  return String(note || '')
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => (line.startsWith('-') || line.startsWith('*') ? line : `- ${line}`));
}

export function buildTemplateLines(items, headerTitle) {
  const lines = [];
  lines.push({
    index: items.length ? '1' : '',
    name: headerTitle || '[정보 없음]',
    qty: '',
    unitPrice: '',
    amount: '',
    remark: '',
  });

  for (const item of items) {
    lines.push({
      index: '',
      name: `${item.no}) ${item.name}`,
      qty: item.qty === null || item.qty === undefined ? '' : String(item.qty),
      unitPrice: item.unitPrice === null || item.unitPrice === undefined ? '' : formatMoney(item.unitPrice),
      amount: formatMoney(item.amount),
      remark: '',
    });
    const noteLines = splitTemplateNote(extractItemNote(item));
    for (const note of noteLines) {
      lines.push({ index: '', name: note, qty: '', unitPrice: '', amount: '', remark: '' });
    }
  }

  return lines;
}

export function parseInvoiceText(text, options = {}) {
  const normalized = normalizeWhitespace(text);
  const company = extractValue(normalized, [
    /발\s*주\s*처\s+([^\t\n]+)/,
    /발주처\s*[:：]?\s*([^\t\n]+)/,
    /업체명\s*[:：]?\s*([^\t\n]+)/,
  ]);
  const customerName = extractValue(normalized, [
    /고\s*객\s*명\s+([^\t\n]+)/,
    /고객명\s*[:：]?\s*([^\t\n]+)/,
    /수신\s*[:：]\s*([^\n]+)/,
    /To\s*[:：]\s*([^\n]+)/i,
  ]);
  const shipName = extractValue(normalized, [
    /선\s*명\s+([^\t\n]+)/,
    /프로젝트\s*[:：]\s*([^\n]+)/,
    /Project\s*[:：]\s*([^\n]+)/i,
  ]).replace(/^M\/V\s*/i, '').replace(/^["']|["']$/g, '').trim();
  const orderNo = extractValue(normalized, [
    /고객계약번호\s*[:：]\s*([^\t\n]+)/,
    /발주번호\s*[:：]\s*([^\n]+)/,
    /Order\s*(?:No\.?)?\s*[:：]\s*([^\n]+)/i,
  ]);
  const requestDateRaw = extractValue(normalized, [
    /요청일자\s*[:：]\s*([0-9./-]+)/,
    /청구\s*일자\s*[:：]\s*([0-9./-]+)/,
  ]);

  const sectionC = between(normalized, /C\.\s*내역/, /총\s*수주\s*금액|운\s*송|D\.\s*처리/);
  const { headerTitle, grouped } = parseGroupedItems(sectionC || normalized);
  let items = grouped.map(convertItemTokens).filter((item) => item.name && item.name !== '[정보 없음]');
  if (!items.length) items = parseSimpleItems(normalized);

  const warnings = [];
  for (const item of items) {
    if (item.qty !== null && item.unitPrice !== null) {
      const calculated = item.qty * item.unitPrice;
      if (Math.abs(calculated - item.amount) > 0.01) {
        warnings.push(`${item.no}) ${item.name}: 입력 금액 ${formatMoney(item.amount)} 대신 계산 금액 ${formatMoney(calculated)} 사용`);
        item.amount = calculated;
      }
    }
  }

  const total = items.reduce((sum, item) => sum + (Number.isFinite(item.amount) ? item.amount : 0), 0);
  const requestDate = toDashedDate(requestDateRaw);
  const invoiceDate = toDashedDate(options.invoiceDate || '') || todayText();
  const sequence = Math.min(99, Math.max(1, Number(options.issueSequence) || 1));
  const invoiceNumberDate = compactDate(requestDate || invoiceDate).slice(2);
  const lines = buildTemplateLines(items, headerTitle || '제품 및 사양');

  if (lines.length > MAX_TEMPLATE_LINES) {
    warnings.push(`품목 줄 수 ${lines.length}개가 양식 범위 ${MAX_TEMPLATE_LINES}줄을 초과합니다.`);
  }

  return {
    toName: normalizeName(customerName),
    toCompany: company || '[정보 없음]',
    invoiceDate,
    requestDate,
    invoiceNumber: `MS-IV-${invoiceNumberDate}KJT${pad2(sequence)}_I_V1`,
    projectNo: shipName ? `M/V " ${shipName} "` : '[정보 없음]',
    orderNo: orderNo || '[정보 없음]',
    items,
    lines,
    total,
    totalText: formatMoney(total),
    warnings,
  };
}

export function mergeInvoices(invoices, options = {}) {
  const base = invoices.find((invoice) => invoice.items?.length) || invoices[0] || parseInvoiceText('', options);
  const warnings = invoices.flatMap((invoice) => invoice.warnings || []);
  const fields = ['toName', 'toCompany', 'projectNo', 'orderNo'];
  for (const field of fields) {
    const values = [...new Set(invoices.map((invoice) => invoice[field]).filter((value) => value && value !== '[정보 없음]'))];
    if (values.length > 1) warnings.push(`${field} 값이 여러 문서에서 다릅니다: ${values.join(' / ')}`);
    if ((!base[field] || base[field] === '[정보 없음]') && values[0]) base[field] = values[0];
  }
  base.warnings = warnings;
  return base;
}

export function excelBufferToText(buffer) {
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) return '';
  const sheet = workbook.Sheets[sheetName];
  return XLSX.utils.sheet_to_csv(sheet, { FS: '\t', RS: '\n', blankrows: false });
}

export function extractPdfText(buffer) {
  const raw = buffer.toString('latin1');
  const strings = [];
  const regex = /\(([^()]|\\.){2,}\)\s*Tj|\[((?:.|\n)*?)\]\s*TJ/g;
  let match;
  while ((match = regex.exec(raw))) {
    strings.push(match[0].replace(/\\[()\\]/g, '').replace(/[()\[\]<>]/g, ' '));
  }
  return strings.join('\n').replace(/\s{2,}/g, ' ').trim();
}

export async function analyzeImageWithGemini(file, apiKey) {
  if (!apiKey) {
    throw new Error('API 키가 없어 이미지 또는 스캔 PDF 분석을 사용할 수 없습니다.');
  }
  const ai = new GoogleGenAI({ apiKey });
  const response = await ai.models.generateContent({
    model: 'gemini-2.5-pro',
    contents: {
      parts: [
        { inlineData: { mimeType: file.type || 'image/png', data: file.dataBase64 } },
        {
          text: [
            '작업요청서 또는 견적서 이미지에서 인보이스 작성용 데이터를 추출해 JSON만 반환한다.',
            '필드: toName, toCompany, projectNo, orderNo, items.',
            'items 필드: no, name, qty, unitPrice, amount, note.',
            '금액은 숫자만 반환하고 불명확한 값은 빈 문자열 또는 0으로 둔다.',
          ].join('\n'),
        },
      ],
    },
    config: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          toName: { type: Type.STRING },
          toCompany: { type: Type.STRING },
          projectNo: { type: Type.STRING },
          orderNo: { type: Type.STRING },
          items: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                no: { type: Type.STRING },
                name: { type: Type.STRING },
                qty: { type: Type.NUMBER },
                unitPrice: { type: Type.NUMBER },
                amount: { type: Type.NUMBER },
                note: { type: Type.STRING },
              },
            },
          },
        },
      },
    },
  });
  const parsed = JSON.parse(response.text || '{}');
  const lines = buildTemplateLines(parsed.items || [], '제품 및 사양');
  const total = (parsed.items || []).reduce((sum, item) => {
    const qty = Number(item.qty || 0);
    const price = Number(item.unitPrice || 0);
    item.amount = qty && price ? qty * price : Number(item.amount || 0);
    return sum + item.amount;
  }, 0);
  const invoiceDate = todayText();
  return {
    toName: normalizeName(parsed.toName),
    toCompany: parsed.toCompany || '[정보 없음]',
    invoiceDate,
    requestDate: '',
    invoiceNumber: '',
    projectNo: parsed.projectNo || '[정보 없음]',
    orderNo: parsed.orderNo || '[정보 없음]',
    items: parsed.items || [],
    lines,
    total,
    totalText: formatMoney(total),
    warnings: lines.length > MAX_TEMPLATE_LINES ? [`품목 줄 수 ${lines.length}개가 양식 범위 ${MAX_TEMPLATE_LINES}줄을 초과합니다.`] : [],
  };
}

export function finalizeInvoice(invoice, options = {}) {
  const invoiceDate = toDashedDate(options.invoiceDate || invoice.invoiceDate) || todayText();
  const sequence = Math.min(99, Math.max(1, Number(options.issueSequence) || 1));
  const dateSource = compactDate(invoice.requestDate || invoiceDate).slice(2);
  return {
    ...invoice,
    invoiceDate,
    invoiceNumber: invoice.invoiceNumber || `MS-IV-${dateSource}KJT${pad2(sequence)}_I_V1`,
    lines: invoice.lines || buildTemplateLines(invoice.items || [], '제품 및 사양'),
  };
}

export function validateForExport(invoice) {
  if ((invoice.lines || []).length > MAX_TEMPLATE_LINES) {
    throw new Error('품목이 양식 범위를 초과함');
  }
}

export async function exportWithExcelCom({ payload, templatePath, outputPath, pdfPath, scriptPath }) {
  await fsp.mkdir(path.dirname(outputPath), { recursive: true });
  const payloadPath = outputPath.replace(/\.xls$/i, '.json');
  const workTemplatePath = outputPath.replace(/\.xls$/i, '.template.xls');
  await fsp.writeFile(payloadPath, JSON.stringify(payload, null, 2), 'utf8');
  await fsp.copyFile(templatePath, workTemplatePath);
  const args = ['//nologo', '//E:jscript', scriptPath, payloadPath, workTemplatePath, outputPath];
  if (pdfPath) args.push(pdfPath);
  await new Promise((resolve, reject) => {
    const child = spawn('cscript', args, { windowsHide: true });
    let stderr = '';
    let stdout = '';
    child.stdout.on('data', (chunk) => { stdout += chunk; });
    child.stderr.on('data', (chunk) => { stderr += chunk; });
    child.on('close', (code) => {
      if (code === 0) resolve();
      else reject(new Error(stderr || stdout || `cscript exited with ${code}`));
    });
  });
  if (!fs.existsSync(outputPath)) {
    throw new Error('Excel 파일 생성에 실패했습니다. Microsoft Excel 설치 상태와 템플릿 접근 권한을 확인하세요.');
  }
  if (pdfPath && !fs.existsSync(pdfPath)) {
    throw new Error('PDF 파일 생성에 실패했습니다. Microsoft Excel PDF 내보내기 기능을 확인하세요.');
  }
  return outputPath;
}

export function fileToBuffer(file) {
  return Buffer.from(file.dataBase64 || '', 'base64');
}

export function templateExists(templatePath) {
  return fs.existsSync(templatePath);
}
