import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  Loader2,
  RefreshCw,
  Upload,
} from 'lucide-react';

type UploadFilePayload = {
  name: string;
  type: string;
  dataBase64: string;
};

type SourceStatus = {
  name: string;
  status: '대기' | '분석 중' | '완료' | '오류';
  method?: string;
  error?: string;
};

type InvoiceLine = {
  index: string;
  name: string;
  qty: string;
  unitPrice: string;
  amount: string;
  remark: string;
};

type InvoiceData = {
  toName: string;
  toCompany: string;
  invoiceDate: string;
  invoiceNumber: string;
  projectNo: string;
  orderNo: string;
  totalText: string;
  lines: InvoiceLine[];
  warnings: string[];
};

const api = async <T,>(path: string, body: unknown): Promise<T> => {
  const response = await fetch(path, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  });
  if (!response.ok) {
    const data = await response.json().catch(() => ({ error: response.statusText }));
    throw new Error(data.error || response.statusText);
  }
  return response.json() as Promise<T>;
};

const fileToPayload = (file: File) =>
  new Promise<UploadFilePayload>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = String(reader.result || '');
      resolve({
        name: file.name,
        type: file.type || 'application/octet-stream',
        dataBase64: result.includes(',') ? result.split(',')[1] : result,
      });
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });

const today = () => new Date().toISOString().slice(0, 10);

const sampleText = `해당
부서\t대표이사\t기술영업\t기술\t설계\t구매\t생산\t품질\t연구소
0\t0\t　\t0\t0\t0\t0\t　
작 업 요 청 서\t작 성\t검 토\t승 인
김진택\t　\t　
문서번호:\tMS-작요-\t260101KJT01
REV.:\t0\t\t\t\t 요청일자:\t2026-02-03
고객계약번호:\tSAMPLE-ORDER-001
A.개요\t　\t 설 치\t　\t 검교정\t　\t 수 리\t0\t납 품
발 주 처\t샘플고객사\t제작 납품 완료일\t260210
고  객  명\t홍길동 매니저\t선      명\tSAMPLE VESSEL
C. 내역
NO.\tI T E M\tSPEC.\tQ'TY\t세부납기\t단 가 \t수주 금액
　\tVISCO SPARE 공급\tMARSEN / VIS 200\t　\t260210\t　\t0
1\tSIGNAL STUD SHORT\t1500150\t2\t　\t80,000\t160,000
2\tO RING\t1500340\t12\t　\t20,000\t240,000
3\tSIGNAL STUD LONG\t1500170\t2\t　\t90,000\t180,000
4\tPACKING HOUSE SIDE\t1500190\t3\t　\t80,000\t240,000
5\tPACKING HOLDER SIDE\t1500200\t3\t　\t80,000\t240,000
6\tLOCK PIN\t1500230 / 7항에 포함\t　\t　\t　\t0
7\tPACKING HOLDER SIDE\t1500240\t1\t　\t250,000\t250,000
8\tCOUPLING FOR PUMP\tCOUPLING ASS\`Y
1500260+1500270+1500280\t1\t　\t300,000\t300,000
9\tCOUPLING CASE\t　\t　\t　\t0
10\tCOUPLING FOR MOTOR\t　\t　\t　\t0
11\tLOCK SCREW\t1500290\t3\t　\t15,000\t45,000
12\tMECHANICAL SEAL\t1500340\t3\t　\t500,000\t1,500,000
13\tRING\t1500360\t3\t　\t25,000\t75,000
14\tDISTANCE TUBE\t1500370\t3\t　\t100,000\t300,000
15\tPUMP PACKING\t1500430\t6\t　\t30,000\t180,000
16\tPACKING CAPILLARY\t1500500\t3\t　\t50,000\t150,000
총 수주 금액\t화폐단위\tKRW\t3,860,000`;

export default function App() {
  const [text, setText] = useState(sampleText);
  const [files, setFiles] = useState<File[]>([]);
  const [statuses, setStatuses] = useState<SourceStatus[]>([]);
  const [invoice, setInvoice] = useState<InvoiceData | null>(null);
  const [issueSequence, setIssueSequence] = useState(1);
  const [invoiceDate, setInvoiceDate] = useState(today());
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');

  const canExport = Boolean(invoice);
  const warnings = useMemo(() => invoice?.warnings || [], [invoice]);

  const updateFiles = (nextFiles: FileList | File[]) => {
    const accepted = Array.from(nextFiles).filter((file) =>
      /\.(txt|csv|xlsx|xls|pdf|png|jpe?g|webp)$/i.test(file.name),
    );
    setFiles(accepted);
    setStatuses(accepted.map((file) => ({ name: file.name, status: '대기' })));
  };

  const buildPayload = async () => ({
    text,
    issueSequence,
    invoiceDate,
    files: await Promise.all(files.map(fileToPayload)),
  });

  const analyze = async () => {
    setBusy(true);
    setMessage('');
    setStatuses((current) => current.map((item) => ({ ...item, status: '분석 중' })));
    try {
      const result = await api<{ invoice: InvoiceData; sources: SourceStatus[] }>('/api/analyze', await buildPayload());
      setInvoice(result.invoice);
      setStatuses(result.sources.length ? result.sources : [{ name: '입력 텍스트', status: '완료', method: 'local-text' }]);
      setMessage('분석 완료');
    } catch (error) {
      setMessage(error instanceof Error ? error.message : '분석 중 오류가 발생했습니다.');
      setStatuses((current) => current.map((item) => ({ ...item, status: '오류' })));
    } finally {
      setBusy(false);
    }
  };

  const download = async (kind: 'excel' | 'pdf') => {
    if (!invoice) return;
    setBusy(true);
    setMessage('');
    try {
      const response = await fetch(`/api/export/${kind}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ invoice, issueSequence, invoiceDate }),
      });
      if (!response.ok) {
        const data = await response.json().catch(() => ({ error: response.statusText }));
        throw new Error(data.error || response.statusText);
      }
      const blob = await response.blob();
      const disposition = response.headers.get('Content-Disposition') || '';
      const match = disposition.match(/filename="?([^"]+)"?/i);
      const filename = match?.[1] || (kind === 'pdf' ? 'invoice_output.pdf' : 'invoice_output.xls');
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement('a');
      anchor.href = url;
      anchor.download = filename;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      URL.revokeObjectURL(url);
      setMessage(`${kind === 'pdf' ? 'PDF' : 'Excel'} 다운로드 시작`);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : '다운로드 중 오류가 발생했습니다.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="app">
      <aside className="sidebar">
        <header className="app-title">
          <FileText size={22} />
          <div>
            <h1>마르센 인보이스 자동 생성</h1>
            <p>작업요청서·견적서 분석</p>
          </div>
        </header>

        <div className="form-grid">
          <label>
            <span>발행 순번</span>
            <input
              type="number"
              min={1}
              max={99}
              value={issueSequence}
              onChange={(event) => setIssueSequence(Math.max(1, Math.min(99, Number(event.target.value) || 1)))}
            />
          </label>
          <label>
            <span>인보이스 일자</span>
            <input type="date" value={invoiceDate} onChange={(event) => setInvoiceDate(event.target.value)} />
          </label>
        </div>

        <label
          className="dropzone"
          onDragOver={(event) => event.preventDefault()}
          onDrop={(event) => {
            event.preventDefault();
            updateFiles(event.dataTransfer.files);
          }}
        >
          <Upload size={22} />
          <span>텍스트, Excel, PDF, 이미지 업로드</span>
          <input
            type="file"
            multiple
            accept=".txt,.csv,.xlsx,.xls,.pdf,.png,.jpg,.jpeg,.webp"
            onChange={(event) => event.target.files && updateFiles(event.target.files)}
          />
        </label>

        <textarea value={text} onChange={(event) => setText(event.target.value)} />

        <div className="button-row">
          <button className="primary" onClick={analyze} disabled={busy}>
            {busy ? <Loader2 className="spin" size={18} /> : <FileSpreadsheet size={18} />}
            인보이스 자동 생성
          </button>
        </div>
        <div className="button-row two">
          <button onClick={() => download('pdf')} disabled={!canExport || busy}>
            <Download size={18} />
            PDF 저장
          </button>
          <button onClick={() => download('excel')} disabled={!canExport || busy}>
            <Download size={18} />
            Excel 저장
          </button>
          <button className="icon" onClick={() => window.location.reload()} title="초기화">
            <RefreshCw size={18} />
          </button>
        </div>

        {message && <div className="message">{message}</div>}

        <section className="status-list">
          {statuses.map((status) => (
            <div key={status.name} className={`status ${status.status === '오류' ? 'error' : ''}`}>
              {status.status === '완료' ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
              <span>{status.name}</span>
              <b>{status.error || status.method || status.status}</b>
            </div>
          ))}
        </section>
      </aside>

      <main className="preview">
        <section className="sheet">
          <div className="sheet-head">
            <h2>Invoice</h2>
            <strong>MARSEN</strong>
          </div>
          <div className="meta">
            <div><b>To.</b><span>:</span><p>{invoice?.toName}<br />{invoice?.toCompany}</p></div>
            <div><b>Date</b><span>:</span><p>{invoice?.invoiceDate}</p></div>
            <div><b>Invoice No.</b><span>:</span><p>{invoice?.invoiceNumber}</p></div>
            <div><b>Project no.</b><span>:</span><p>{invoice?.projectNo}</p></div>
            <div><b>Order No.</b><span>:</span><p>{invoice?.orderNo}</p></div>
          </div>

          <table>
            <thead>
              <tr>
                <th>번호</th>
                <th>제품 및 사양</th>
                <th>수량</th>
                <th>단가</th>
                <th>합계</th>
                <th>비고</th>
              </tr>
            </thead>
            <tbody>
              {(invoice?.lines || []).map((line, index) => (
                <tr key={`${line.name}-${index}`}>
                  <td>{line.index}</td>
                  <td>{line.name}</td>
                  <td>{line.qty}</td>
                  <td>{line.unitPrice}</td>
                  <td>{line.amount}</td>
                  <td>{line.remark}</td>
                </tr>
              ))}
            </tbody>
          </table>

          <div className="total">
            <b>TOTAL (KOREA WON)</b>
            <strong>{invoice?.totalText || '0'}</strong>
            <span>부가세 별도</span>
          </div>
        </section>

        {warnings.length > 0 && (
          <section className="warnings">
            {warnings.map((warning) => <p key={warning}>{warning}</p>)}
          </section>
        )}
      </main>
    </div>
  );
}
