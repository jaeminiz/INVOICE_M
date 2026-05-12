import { COMPANY_INFO } from './invoice.defaults';
import { makeInvoiceNo } from './invoice-number';
import type { InvoiceData, InvoiceItem } from './invoice.types';
import { getTodayDate } from '../../shared/utils/date';

export const normalizeInvoiceData = (raw: Partial<InvoiceData>, sequence: number): InvoiceData => {
  const items: InvoiceItem[] = (raw.items ?? []).map((item, index) => {
    const qty = Number(item.qty ?? 0);
    const price = Number(item.price ?? 0);
    const safeQty = Number.isFinite(qty) ? qty : 0;
    const safePrice = Number.isFinite(price) ? price : 0;

    return {
      id: item.id || `${index + 1})`,
      name: item.name || 'Unnamed item',
      desc: item.desc || '',
      qty: safeQty,
      price: safePrice,
      // Validation layer always recalculates line totals.
      total: safeQty * safePrice,
    };
  });

  const calculatedTotal = items.reduce((sum, item) => sum + item.total, 0);

  return {
    to: raw.to?.trim() || '수신처 입력 필요',
    date: getTodayDate(),
    from: COMPANY_INFO.from,
    tel: COMPANY_INFO.tel,
    fax: COMPANY_INFO.fax,
    email: COMPANY_INFO.email,
    invoiceNo: makeInvoiceNo(sequence),
    projectNo: raw.projectNo?.trim() || '-',
    orderNo: raw.orderNo?.trim() || '-',
    category: raw.category?.trim() || '',
    items,
    // Validation layer always recalculates invoice total.
    total: calculatedTotal,
  };
};

