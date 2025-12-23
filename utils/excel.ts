
import { RawRow, DisputeRecord, OpayoRow, PenairRow } from '../types';

declare const XLSX: any;

const createWorker = (workerCode: string) => {
  const blob = new Blob([workerCode], { type: 'application/javascript' });
  return new Worker(URL.createObjectURL(blob));
};

/**
 * High-performance worker script. 
 * Using 'header: 1' returns an array of arrays, which is significantly 
 * faster than 'sheet_to_json' for 100k+ rows because it avoids object key overhead.
 */
const workerScript = `
  importScripts('https://cdn.sheetjs.com/xlsx-0.18.5/package/dist/xlsx.full.min.js');
  self.onmessage = function(e) {
    const { buffer } = e.data;
    try {
      const workbook = XLSX.read(buffer, { 
        type: 'array',
        cellDates: false,
        cellStyles: false,
        cellFormula: false,
        bookVBA: false
      });
      const sheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[sheetName];
      
      // Use header: 1 for maximum speed and lower memory usage
      const rows = XLSX.utils.sheet_to_json(sheet, { 
        header: 1, 
        raw: true, 
        defval: "" 
      });

      // Convert array of arrays to objects manually for compatibility with the rest of the app
      if (rows.length === 0) {
        self.postMessage({ success: true, payload: [] });
        return;
      }

      const headers = rows[0];
      const jsonData = [];
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        const obj = {};
        for (let j = 0; j < headers.length; j++) {
          obj[headers[j]] = row[j];
        }
        jsonData.push(obj);
      }
      
      self.postMessage({ success: true, payload: jsonData });
    } catch (err) {
      self.postMessage({ success: false, error: err.message });
    }
  };
`;

export const parseFile = async (file: File): Promise<RawRow[]> => {
  const buffer = await file.arrayBuffer();
  return new Promise((resolve, reject) => {
    const worker = createWorker(workerScript);
    // Use Transferable Objects to pass the buffer without copying it
    worker.postMessage({ buffer }, [buffer]);
    
    worker.onmessage = (e) => {
      worker.terminate();
      if (e.data.success) resolve(e.data.payload);
      else reject(new Error(e.data.error));
    };
    
    worker.onerror = (err) => {
      worker.terminate();
      reject(new Error("Worker error during Excel parsing"));
    };
  });
};

const findKey = (row: RawRow, possibleKeys: string[]): string | undefined => {
  const keys = Object.keys(row);
  const normalizedKeys = keys.map(k => k.trim().toLowerCase().replace(/[^a-z0-9]/g, ''));
  for (const target of possibleKeys) {
    const normalizedTarget = target.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
    const index = normalizedKeys.indexOf(normalizedTarget);
    if (index !== -1) return keys[index];
  }
  return undefined;
};

const fastCleanAmt = (val: any): number => {
  if (typeof val === 'number') return val;
  if (!val) return 0;
  const s = String(val);
  let res = "";
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if ((c >= '0' && c <= '9') || c === '.' || c === '-') res += c;
  }
  const n = parseFloat(res);
  return isNaN(n) ? 0 : n;
};

const formatExcelDate = (val: any): string => {
  if (!val || val === 'N/A') return 'N/A';
  const num = Number(val);
  if (!isNaN(num) && num > 29000 && num < 60000) {
    const date = new Date(Math.round((num - 25569) * 86400 * 1000));
    return date.toLocaleDateString('en-GB');
  }
  return String(val);
};

export const normalizeData = (rows: RawRow[]): DisputeRecord[] => {
  if (rows.length === 0) return [];
  const sample = rows[0];
  const m = {
    cycle: findKey(sample, ['cycle', 'cycle no']),
    merchant: findKey(sample, ['merchant', 'merchant name']),
    dueDate: findKey(sample, ['due date', 'reply by']),
    caseRef: findKey(sample, ['case reference', 'case ref', 'caseid', 'reference']),
    reasonCode: findKey(sample, ['reason code', 'reason']),
    reasonCat: findKey(sample, ['reason category', 'category']),
    transDate: findKey(sample, ['transaction date', 'trans date']),
    transAmt: findKey(sample, ['transaction amount', 'amount']),
    datePost: findKey(sample, ['date post', 'post date']),
    disputeAmt: findKey(sample, ['dispute amount', 'disputed amount']),
    last4: findKey(sample, ['card last 4', 'last 4', 'account number'])
  };

  const len = rows.length;
  const results: DisputeRecord[] = new Array(len);
  for (let i = 0; i < len; i++) {
    const row = rows[i];
    results[i] = {
      cycle: m.cycle ? String(row[m.cycle]) : 'N/A',
      merchant: m.merchant ? String(row[m.merchant]) : 'N/A',
      dueDate: m.dueDate ? formatExcelDate(row[m.dueDate]) : 'N/A',
      caseReference: m.caseRef ? String(row[m.caseRef]) : 'N/A',
      reasonCode: m.reasonCode ? String(row[m.reasonCode]) : 'N/A',
      reasonCategory: m.reasonCat ? String(row[m.reasonCat]) : 'N/A',
      transactionDate: m.transDate ? formatExcelDate(row[m.transDate]) : 'N/A',
      transactionAmount: m.transAmt ? fastCleanAmt(row[m.transAmt]) : 0,
      datePost: m.datePost ? formatExcelDate(row[m.datePost]) : 'N/A',
      disputeAmount: m.disputeAmt ? fastCleanAmt(row[m.disputeAmt]) : 0,
      cardLast4: m.last4 ? String(row[m.last4]).replace(/[^0-9]/g, "").slice(-4) : 'N/A',
      opayoMatch: 'N/A',
      originalRow: row
    };
  }
  return results;
};

export const parseOpayoData = (rows: RawRow[]): OpayoRow[] => {
  if (rows.length === 0) return [];
  const sample = rows[0];
  const m = {
    amt: findKey(sample, ['Amount(Inc. Surcharge)', 'Amount']),
    last4: findKey(sample, ['last 4 digits', 'last 4']),
    ref: findKey(sample, ['Reference', 'Ref']),
    bAddr: findKey(sample, ['Booking Address']),
    tAddr: findKey(sample, ['Transaction Address'])
  };

  const results: OpayoRow[] = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const amt = fastCleanAmt(row[m.amt!]);
    const l4 = String(row[m.last4!] || '').replace(/[^0-9]/g, "").slice(-4);
    if (amt !== 0 && l4.length === 4) {
      results.push({
        amount: amt,
        last4: l4,
        reference: m.ref ? String(row[m.ref] || '') : '',
        bookingAddress: m.bAddr ? String(row[m.bAddr] || '') : '',
        transAddress: m.tAddr ? String(row[m.tAddr] || '') : ''
      });
    }
  }
  return results;
};

export const parsePenairData = (rows: RawRow[]): PenairRow[] => {
  if (rows.length === 0) return [];
  const sample = rows[0];
  const m = {
    inet: findKey(sample, ['Inet Ref', 'InetRef']),
    fNum: findKey(sample, ['Folder Number']),
    tDat: findKey(sample, ['Travel Date']),
    org: findKey(sample, ['Origin']),
    dest: findKey(sample, ['Destination']),
    air: findKey(sample, ['Airline Code']),
    inv: findKey(sample, ['Invoice date']),
    ret: findKey(sample, ['Return Date']),
    eml: findKey(sample, ['Email ID'])
  };

  return rows.map(row => ({
    inetRef: String(row[m.inet!] || ''),
    folderNumber: m.fNum ? String(row[m.fNum] || '') : '',
    travelDate: m.tDat ? formatExcelDate(row[m.tDat]) : '',
    origin: m.org ? String(row[m.org] || '') : '',
    destination: m.dest ? String(row[m.dest] || '') : '',
    airlineCode: m.air ? String(row[m.air] || '') : '',
    invoiceDate: m.inv ? formatExcelDate(row[m.inv]) : '',
    returnDate: m.ret ? formatExcelDate(row[m.ret]) : '',
    emailId: m.eml ? String(row[m.eml] || '') : ''
  }));
};
