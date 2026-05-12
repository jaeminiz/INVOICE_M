import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import type { InvoiceData } from '../../domain/invoice/invoice.types';

const LOGO_URL = 'https://lh3.googleusercontent.com/d/1mcha7jw9odqNbcYe3JCwgzpDOPFeQMK9';
const STAMP_URL = 'https://lh3.googleusercontent.com/d/1fTqC0l8dCv1ufHa9CDI4Ck1MoaprbtBY';

const fetchImageAsBase64 = async (url: string): Promise<string | null> => {
  try {
    const response = await fetch(url);
    if (!response.ok) return null;
    const blob = await response.blob();
    return await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result ?? ''));
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
};

export const exportInvoiceExcel = async (invoiceData: InvoiceData) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('표지 (국내해운-INVOICE)', {
    pageSetup: {
      paperSize: 9,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.3, right: 0.3, top: 0.3, bottom: 0.3, header: 0, footer: 0 },
    },
  });

  sheet.views = [{ showGridLines: false }];

  const colWidths = [2.22, 2.89, 0.89, 0.3, 2.89, 2.55, 2.55, 2.55, 2.55, 23.33, 5.22, 6.89, 1.78, 1.78, 1.78, 7.78, 9.55];
  sheet.columns = colWidths.map((width) => ({ width }));
  sheet.getColumn(4).hidden = true;

  const rowHeights: Record<number, number> = {
    1: 12.95,
    2: 12.95,
    3: 12.95,
    4: 9,
    5: 5.25,
    6: 11.25,
    7: 11.25,
    8: 3.75,
    9: 11.25,
    10: 11.25,
    11: 3.75,
    12: 3.75,
    13: 11.25,
    14: 11.25,
    15: 3.75,
    16: 11.25,
    17: 11.25,
    18: 3.75,
    19: 4.5,
    20: 11.25,
    21: 11.25,
    22: 11.25,
    23: 11.25,
    24: 5.25,
    25: 21.75,
    26: 3.95,
    51: 23.25,
    52: 5.25,
    58: 9.75,
    59: 24,
  };
  for (let r = 27; r <= 50; r += 1) rowHeights[r] = 14.25;
  for (let r = 53; r <= 57; r += 1) rowHeights[r] = 14.25;
  Object.entries(rowHeights).forEach(([r, h]) => {
    sheet.getRow(Number(r)).height = h;
  });

  const merges = [
    'A1:K3',
    'L1:O3',
    'P1:P3',
    'Q1:Q3',
    'A4:Q4',
    'A5:Q5',
    'A6:B6',
    'H6:J6',
    'N6:Q6',
    'A7:B7',
    'H7:J7',
    'A9:B9',
    'H9:J9',
    'A10:B10',
    'H10:J10',
    'A11:Q11',
    'A12:Q12',
    'A13:B13',
    'H13:K13',
    'A14:B14',
    'H14:J14',
    'A16:B16',
    'H16:J16',
    'A17:B17',
    'H17:J17',
    'A18:Q18',
    'A19:Q19',
    'A20:F20',
    'H20:J20',
    'A21:F21',
    'H21:J21',
    'A22:F22',
    'H22:J22',
    'A23:Q23',
    'A24:Q24',
    'A25:C25',
    'D25:J25',
    'L25:N25',
    'O25:P25',
    'A26:Q26',
    'A51:C51',
    'D51:J51',
    'L51:N51',
    'O51:P51',
    'A53:Q53',
    'A54:Q54',
    'A55:Q55',
    'A56:Q56',
    'A57:Q57',
    'A59:Q59',
  ];
  for (let r = 27; r <= 50; r += 1) {
    merges.push(`A${r}:C${r}`, `E${r}:J${r}`, `L${r}:N${r}`, `O${r}:P${r}`);
  }
  merges.forEach((m) => sheet.mergeCells(m));

  const fontTitle: Partial<ExcelJS.Font> = { name: 'Arial', size: 28, bold: true };
  const fontBold: Partial<ExcelJS.Font> = { name: 'Arial', size: 8, bold: true };
  const fontNormal: Partial<ExcelJS.Font> = { name: 'Arial', size: 8 };

  sheet.getCell('A1').value = 'Invoice';
  sheet.getCell('A1').font = fontTitle;
  sheet.getCell('A1').alignment = { vertical: 'middle', horizontal: 'left' };

  sheet.getCell('A6').value = 'To.';
  sheet.getCell('A6').font = fontBold;
  sheet.getCell('G6').value = ':';
  sheet.getCell('G6').font = fontBold;
  sheet.getCell('H6').value = invoiceData.to.split('\n')[0] ?? '';
  sheet.getCell('H6').font = fontBold;
  sheet.getCell('H7').value = invoiceData.to.split('\n')[1] ?? '';
  sheet.getCell('H7').font = fontBold;

  sheet.getCell('L6').value = 'Date';
  sheet.getCell('L6').font = fontBold;
  sheet.getCell('M6').value = ':';
  sheet.getCell('M6').font = fontBold;
  sheet.getCell('N6').value = invoiceData.date;
  sheet.getCell('N6').font = fontBold;

  sheet.getCell('A13').value = 'From';
  sheet.getCell('A13').font = fontBold;
  sheet.getCell('G13').value = ':';
  sheet.getCell('G13').font = fontBold;
  sheet.getCell('H13').value = invoiceData.from;
  sheet.getCell('H13').font = fontBold;

  sheet.getCell('A16').value = 'Tel.';
  sheet.getCell('A16').font = fontBold;
  sheet.getCell('G16').value = ':';
  sheet.getCell('G16').font = fontBold;
  sheet.getCell('H16').value = invoiceData.tel;
  sheet.getCell('H16').font = fontBold;

  sheet.getCell('L16').value = 'E-mail';
  sheet.getCell('L16').font = fontBold;
  sheet.getCell('M16').value = ':';
  sheet.getCell('M16').font = fontBold;
  sheet.getCell('N16').value = invoiceData.email;
  sheet.getCell('N16').font = fontBold;

  sheet.getCell('A17').value = 'Fax';
  sheet.getCell('A17').font = fontBold;
  sheet.getCell('G17').value = ':';
  sheet.getCell('G17').font = fontBold;
  sheet.getCell('H17').value = invoiceData.fax;
  sheet.getCell('H17').font = fontBold;

  sheet.getCell('A20').value = 'Invoice No.';
  sheet.getCell('A20').font = fontBold;
  sheet.getCell('G20').value = ':';
  sheet.getCell('G20').font = fontBold;
  sheet.getCell('H20').value = invoiceData.invoiceNo;
  sheet.getCell('H20').font = fontBold;

  sheet.getCell('A21').value = 'Project no.';
  sheet.getCell('A21').font = fontBold;
  sheet.getCell('G21').value = ':';
  sheet.getCell('G21').font = fontBold;
  sheet.getCell('H21').value = invoiceData.projectNo;
  sheet.getCell('H21').font = fontBold;

  sheet.getCell('A22').value = 'Order No.';
  sheet.getCell('A22').font = fontBold;
  sheet.getCell('G22').value = ':';
  sheet.getCell('G22').font = fontBold;
  sheet.getCell('H22').value = invoiceData.orderNo;
  sheet.getCell('H22').font = fontBold;

  const headers: Record<string, string> = {
    A25: '번호',
    D25: '제품 및 사양',
    K25: '수량',
    L25: '단가',
    O25: '합계',
    Q25: '비고',
  };

  Object.entries(headers).forEach(([addr, value]) => {
    const c = sheet.getCell(addr);
    c.value = value;
    c.font = fontBold;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    c.border = {
      top: { style: 'medium' },
      bottom: { style: 'medium' },
      left: { style: 'thin' },
      right: { style: 'thin' },
    };
  });

  for (let r = 27; r <= 50; r += 1) {
    const row = sheet.getRow(r);
    for (let c = 1; c <= 17; c += 1) {
      row.getCell(c).font = fontNormal;
    }
  }

  let dataRow = 27;
  if (invoiceData.category) {
    sheet.getCell(`A${dataRow}`).value = '1';
    sheet.getCell(`A${dataRow}`).alignment = { horizontal: 'center' };
    sheet.getCell(`E${dataRow}`).value = invoiceData.category;
    sheet.getCell(`E${dataRow}`).font = fontBold;
    dataRow += 1;
  }

  for (const item of invoiceData.items) {
    if (dataRow > 50) break;

    sheet.getCell(`E${dataRow}`).value = item.name;
    sheet.getCell(`K${dataRow}`).value = item.qty;
    sheet.getCell(`L${dataRow}`).value = item.price;
    sheet.getCell(`O${dataRow}`).value = item.total;

    sheet.getCell(`K${dataRow}`).alignment = { horizontal: 'center' };
    sheet.getCell(`L${dataRow}`).alignment = { horizontal: 'right' };
    sheet.getCell(`O${dataRow}`).alignment = { horizontal: 'right' };
    sheet.getCell(`L${dataRow}`).numFmt = '#,##0';
    sheet.getCell(`O${dataRow}`).numFmt = '#,##0';

    if (item.desc) {
      sheet.getCell(`Q${dataRow}`).value = item.desc;
    }

    dataRow += 1;
  }

  for (let c = 1; c <= 17; c += 1) {
    const col = sheet.getColumn(c).letter;
    sheet.getCell(`${col}13`).border = { bottom: { style: 'thin' } };
    sheet.getCell(`${col}20`).border = { top: { style: 'thin' } };
    sheet.getCell(`${col}51`).border = { top: { style: 'thin' }, bottom: { style: 'thin' } };
    sheet.getCell(`${col}59`).border = { top: { style: 'medium' } };
  }

  sheet.getRow(51).font = { name: 'Arial', size: 9, bold: true };
  sheet.getCell('D51').value = 'TOTAL  (KOREA WON)';
  sheet.getCell('D51').alignment = { horizontal: 'center', vertical: 'middle' };
  sheet.getCell('O51').value = invoiceData.total;
  sheet.getCell('O51').numFmt = '#,##0';
  sheet.getCell('Q51').value = '부가세 별도';
  sheet.getCell('Q51').alignment = { horizontal: 'right', vertical: 'middle' };

  sheet.getCell('A53').value = 'REMARKS :';
  sheet.getCell('A53').font = fontBold;
  sheet.getCell('A54').value = '1) 결제 조건 : 인보이스 후 3 개월 어음';
  sheet.getCell('A54').font = fontBold;
  sheet.getCell('A55').value = '2) 입금 요청 계좌 : 하나은행 376-890013-81504 / 마르센';
  sheet.getCell('A55').font = fontBold;

  sheet.getCell('A59').value =
    'Marsen Co.,LTD.    Tel. +82-51-831-2108 Fax. +82-51-831-2109\nSaejinmok-gil 5, Gangseo Gu, Busan, KOREA    E-mail: marsen@marsen.co.kr';
  sheet.getCell('A59').font = fontBold;
  sheet.getCell('A59').alignment = { wrapText: true, horizontal: 'center', vertical: 'middle' };

  const logoBase64 = await fetchImageAsBase64(LOGO_URL);
  if (logoBase64) {
    const logoId = workbook.addImage({ base64: logoBase64, extension: 'png' });
    sheet.addImage(logoId, {
      tl: { col: 14, row: 1 },
      ext: { width: 159, height: 24 },
    });
  }

  const stampBase64 = await fetchImageAsBase64(STAMP_URL);
  if (stampBase64) {
    const stampId = workbook.addImage({ base64: stampBase64, extension: 'png' });
    sheet.addImage(stampId, {
      tl: { col: 11, row: 52, nativeColOff: 33 * 10000, nativeRowOff: 6 * 10000 },
      ext: { width: 234, height: 95 },
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer]), `${invoiceData.invoiceNo}.xlsx`);
};
