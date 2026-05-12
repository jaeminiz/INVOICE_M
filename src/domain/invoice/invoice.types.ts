export type InvoiceItem = {
  id: string;
  name: string;
  desc?: string;
  qty: number;
  price: number;
  total: number;
};

export type InvoiceData = {
  to: string;
  date: string;
  from: string;
  tel: string;
  fax: string;
  email: string;
  invoiceNo: string;
  projectNo: string;
  orderNo: string;
  category: string;
  items: InvoiceItem[];
  total: number;
};

