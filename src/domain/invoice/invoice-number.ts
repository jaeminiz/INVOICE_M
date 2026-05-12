import { getTodayDateShort } from '../../shared/utils/date';

export const makeInvoiceNo = (sequence: number) =>
  `MS-IV-${getTodayDateShort()}KJT${String(sequence).padStart(2, '0')}_I_V1`;
