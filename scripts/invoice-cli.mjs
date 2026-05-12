import fs from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';

const COMPANY_INFO = {
  from: 'Jin-Taek, Kim / T. Sales Team Senior Manager',
  tel: '051-831-2108',
  fax: '051-831-2109',
  email: 'marsen@marsen.co.kr',
};

function getTodayDate() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function getTodayDateShort() {
  const now = new Date();
  const year = String(now.getFullYear()).slice(-2);
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}${month}${day}`;
}

function makeInvoiceNo(seq) {
  return `MS-IV-${getTodayDateShort()}KJT${String(seq).padStart(2, '0')}_I_V1`;
}

function parseArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i];
    if (!token.startsWith('--')) continue;
    const key = token.slice(2);
    const value = argv[i + 1];
    if (!value || value.startsWith('--')) {
      args[key] = true;
    } else {
      args[key] = value;
      i += 1;
    }
  }
  return args;
}

function findField(text, labels) {
  for (const label of labels) {
    const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const match = text.match(new RegExp(`${escaped}\\s*[:：]\\s*(.+)`, 'i'));
    if (match?.[1]) return match[1].trim();
  }
  return '';
}

function parseMoney(raw) {
  return Number(String(raw).replace(/[^\d.-]/g, '')) || 0;
}

function parseItemsFromText(text) {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  const items = [];
  for (const line of lines) {
    const match = line.match(
      /^(?:\d+[.)-]?\s*)?(.+?)\s+(?:(\d+(?:\.\d+)?)\s*(?:EA|PCS|개|수량)?\s*(?:x|X|\*)\s*)?([\d,]+)\s*$/i,
    );
    if (!match) continue;
    const name = match[1].trim();
    const qty = match[2] ? Number(match[2]) : 1;
    const price = parseMoney(match[3]);
    if (!name || price <= 0) continue;
    items.push({
      id: `${items.length + 1})`,
      name,
      desc: '',
      qty,
      price,
      total: qty * price,
    });
  }
  return items;
}

function normalizeData(raw, seq) {
  const items = (raw.items ?? []).map((item, index) => {
    const qty = Number(item.qty ?? 0);
    const price = Number(item.price ?? 0);
    const total = Number(item.total ?? qty * price);
    return {
      id: item.id || `${index + 1})`,
      name: item.name || 'Unnamed item',
      desc: item.desc || '',
      qty: Number.isFinite(qty) ? qty : 0,
      price: Number.isFinite(price) ? price : 0,
      total: Number.isFinite(total) ? total : 0,
    };
  });

  const calcTotal = items.reduce((sum, item) => sum + item.total, 0);
  return {
    to: raw.to?.trim() || '수신처 입력 필요',
    date: getTodayDate(),
    from: COMPANY_INFO.from,
    tel: COMPANY_INFO.tel,
    fax: COMPANY_INFO.fax,
    email: COMPANY_INFO.email,
    invoiceNo: makeInvoiceNo(seq),
    projectNo: raw.projectNo?.trim() || '-',
    orderNo: raw.orderNo?.trim() || '-',
    category: raw.category?.trim() || '',
    items,
    total: Number.isFinite(Number(raw.total)) && Number(raw.total) > 0 ? Number(raw.total) : calcTotal,
  };
}

function buildDataFromText(text, seq) {
  const items = parseItemsFromText(text);
  const total = items.reduce((sum, item) => sum + item.total, 0);
  return normalizeData(
    {
      to: findField(text, ['수신', 'To', '고객', '발주처']),
      projectNo: findField(text, ['프로젝트', 'Project', '선박', '호선']),
      orderNo: findField(text, ['발주번호', 'Order No', 'Order', 'PO']),
      category: findField(text, ['분류', 'Category']),
      items,
      total,
    },
    seq,
  );
}

async function writeInvoiceExcel(data, outPath) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Invoice', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  sheet.columns = [{ width: 8 }, { width: 42 }, { width: 10 }, { width: 16 }, { width: 16 }, { width: 18 }];
  sheet.mergeCells('A1:F1');
  sheet.getCell('A1').value = 'INVOICE';
  sheet.getCell('A1').font = { name: 'Arial', size: 24, bold: true };

  const infoRows = [
    ['To', data.to],
    ['Date', data.date],
    ['From', data.from],
    ['Tel', data.tel],
    ['Fax', data.fax],
    ['E-mail', data.email],
    ['Invoice No.', data.invoiceNo],
    ['Project no.', data.projectNo],
    ['Order no.', data.orderNo],
  ];

  let row = 3;
  for (const [label, value] of infoRows) {
    sheet.mergeCells(`B${row}:F${row}`);
    sheet.getCell(`A${row}`).value = label;
    sheet.getCell(`A${row}`).font = { bold: true };
    sheet.getCell(`B${row}`).value = value;
    row += 1;
  }

  row += 1;
  const headerRow = row;
  const headers = ['No.', 'Description', 'Qty', 'Unit Price', 'Amount', 'Remarks'];
  headers.forEach((header, idx) => {
    const cell = sheet.getCell(headerRow, idx + 1);
    cell.value = header;
    cell.font = { bold: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE68A' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  row += 1;
  if (data.category) {
    sheet.getCell(`A${row}`).value = '1';
    sheet.getCell(`B${row}`).value = data.category;
    sheet.mergeCells(`B${row}:F${row}`);
    row += 1;
  }

  for (const item of data.items) {
    sheet.getCell(`A${row}`).value = item.id;
    sheet.getCell(`B${row}`).value = item.name;
    sheet.getCell(`C${row}`).value = item.qty;
    sheet.getCell(`D${row}`).value = item.price;
    sheet.getCell(`E${row}`).value = item.total;
    sheet.getCell(`F${row}`).value = item.desc || '';
    sheet.getCell(`D${row}`).numFmt = '#,##0';
    sheet.getCell(`E${row}`).numFmt = '#,##0';
    row += 1;
  }

  const totalRow = row + 1;
  sheet.mergeCells(`A${totalRow}:D${totalRow}`);
  sheet.getCell(`A${totalRow}`).value = 'TOTAL (KOREA WON)';
  sheet.getCell(`A${totalRow}`).font = { bold: true };
  sheet.getCell(`E${totalRow}`).value = data.total;
  sheet.getCell(`E${totalRow}`).numFmt = '#,##0';
  sheet.getCell(`E${totalRow}`).font = { bold: true };

  for (let r = headerRow; r <= totalRow; r += 1) {
    for (let c = 1; c <= 6; c += 1) {
      sheet.getCell(r, c).border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' },
      };
    }
  }

  await workbook.xlsx.writeFile(outPath);
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  const inputPath = args.input;
  const seq = Math.max(1, Math.min(99, Number(args.seq || 1)));
  const outPath = path.resolve(args.out || `invoice-${makeInvoiceNo(seq)}.xlsx`);

  if (!inputPath) {
    console.error('Usage: node scripts/invoice-cli.mjs --input <file.txt|file.json> [--out output.xlsx] [--seq 1]');
    process.exit(1);
  }

  const absInput = path.resolve(inputPath);
  const content = await fs.readFile(absInput, 'utf-8');
  const isJson = /\.json$/i.test(absInput) || args.json === true;

  const data = isJson ? normalizeData(JSON.parse(content), seq) : buildDataFromText(content, seq);
  await writeInvoiceExcel(data, outPath);
  console.log(`Generated: ${outPath}`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
