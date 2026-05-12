import { GoogleGenAI, Type } from '@google/genai';
import { getTodayDate } from '../../shared/utils/date';
import { makeInvoiceNo } from '../../domain/invoice/invoice-number';
import { normalizeInvoiceData } from '../../domain/invoice/invoice-validator';
import type { InvoiceData, InvoiceItem } from '../../domain/invoice/invoice.types';

type GenerateInvoiceParams = {
  inputText: string;
  attachmentFile: File | null;
  sequence: number;
  apiKey?: string;
};

const toBase64 = (file: File) =>
  new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = String(reader.result ?? '');
      const commaIndex = result.indexOf(',');
      resolve(commaIndex >= 0 ? result.slice(commaIndex + 1) : result);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });

const findField = (text: string, labels: string[]) => {
  for (const label of labels) {
    const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const match = text.match(new RegExp(`${escaped}\\s*[:：]\\s*(.+)`, 'i'));
    if (match?.[1]) return match[1].trim();
  }
  return '';
};

const parseMoney = (raw: string) => Number(raw.replace(/[^\d.-]/g, '')) || 0;

const parseItemsFromText = (text: string): InvoiceItem[] => {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  const items: InvoiceItem[] = [];

  for (const line of lines) {
    const matched = line.match(
      /^(?:\d+[.)-]?\s*)?(.+?)\s+(?:(\d+(?:\.\d+)?)\s*(?:EA|PCS|개|수량)?\s*(?:x|X|\*)\s*)?([\d,]+)\s*$/i,
    );
    if (!matched) continue;

    const name = matched[1].trim();
    const qty = matched[2] ? Number(matched[2]) : 1;
    const price = parseMoney(matched[3]);
    if (!name || price <= 0) continue;

    items.push({
      id: `${items.length + 1})`,
      name,
      qty,
      price,
      total: qty * price,
    });
  }

  return items;
};

const buildLocalInvoiceData = (text: string, sequence: number): InvoiceData => {
  const items = parseItemsFromText(text);
  const to = findField(text, ['수신', 'To', '고객', '발주처']);
  const projectNo = findField(text, ['프로젝트', 'Project', '선박', '호선']);
  const orderNo = findField(text, ['발주번호', 'Order No', 'Order', 'PO']);
  const category = findField(text, ['분류', 'Category']);

  return normalizeInvoiceData(
    {
      to: to || '수신처 입력 필요',
      projectNo: projectNo || '-',
      orderNo: orderNo || '-',
      category: category || '',
      items,
    },
    sequence,
  );
};

export const generateInvoice = async ({
  inputText,
  attachmentFile,
  sequence,
  apiKey,
}: GenerateInvoiceParams): Promise<InvoiceData> => {
  const localOnlyMode = !apiKey;
  if (localOnlyMode) {
    if (!inputText.trim()) {
      throw new Error('API 키 없이 사용할 때는 텍스트 입력이 필요합니다. 이미지/PDF는 텍스트를 붙여 넣어 주세요.');
    }
    return buildLocalInvoiceData(inputText, sequence);
  }

  const ai = new GoogleGenAI({ apiKey });

  const instruction = [
    '너는 인보이스 추출 엔진이다.',
    '작업요청서/견적서 텍스트 또는 첨부 파일에서 인보이스 데이터를 추출해서 JSON으로 반환한다.',
    `date는 반드시 오늘 날짜(${getTodayDate()})로 고정한다.`,
    `invoiceNo는 반드시 ${makeInvoiceNo(sequence)} 를 사용한다.`,
    'tel/fax/email은 비워도 되며, 결과에서 누락돼도 된다.',
    'items의 total은 qty*price로 계산한다.',
    '불명확한 값은 빈 문자열 또는 0으로 둔다.',
    '',
    '[원문 텍스트]',
    inputText || '(텍스트 없음)',
  ].join('\n');

  let contents: string | { parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> } = instruction;

  if (attachmentFile) {
    const base64 = await toBase64(attachmentFile);
    contents = {
      parts: [
        {
          inlineData: {
            mimeType: attachmentFile.type || 'application/octet-stream',
            data: base64,
          },
        },
        { text: instruction },
      ],
    };
  }

  const response = await ai.models.generateContent({
    model: 'gemini-2.5-pro',
    contents,
    config: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          to: { type: Type.STRING },
          from: { type: Type.STRING },
          projectNo: { type: Type.STRING },
          orderNo: { type: Type.STRING },
          category: { type: Type.STRING },
          items: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                id: { type: Type.STRING },
                name: { type: Type.STRING },
                desc: { type: Type.STRING },
                qty: { type: Type.NUMBER },
                price: { type: Type.NUMBER },
                total: { type: Type.NUMBER },
              },
            },
          },
          total: { type: Type.NUMBER },
        },
      },
    },
  });

  if (!response.text) {
    throw new Error('AI response is empty');
  }

  const parsed = JSON.parse(response.text) as Partial<InvoiceData>;
  return normalizeInvoiceData(parsed, sequence);
};

