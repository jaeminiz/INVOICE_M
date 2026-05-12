import { getTodayDate } from '../../shared/utils/date';
import { makeInvoiceNo } from './invoice-number';
import type { InvoiceData } from './invoice.types';

export const COMPANY_INFO = {
  from: 'Jin-Taek, Kim / T. Sales Team Senior Manager',
  tel: '051-831-2108',
  fax: '051-831-2109',
  email: 'marsen@marsen.co.kr',
};

export const createDefaultInvoiceData = (sequence: number): InvoiceData => ({
  to: '수신처 입력 필요',
  date: getTodayDate(),
  from: COMPANY_INFO.from,
  tel: COMPANY_INFO.tel,
  fax: COMPANY_INFO.fax,
  email: COMPANY_INFO.email,
  invoiceNo: makeInvoiceNo(sequence),
  projectNo: '',
  orderNo: '',
  category: '',
  items: [],
  total: 0,
});

