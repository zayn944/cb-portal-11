
import { DisputeRecord, OpayoRow, PenairRow } from '../types';

const cleanId = (val: any): string => {
  if (val === null || val === undefined) return '';
  let str = String(val).trim();
  str = str.replace(/\.0+$/, ''); 
  return str.toLowerCase();
};

export const findAnomalies = (baseData: DisputeRecord[], newData: DisputeRecord[]): DisputeRecord[] => {
  // Use a Set for O(1) case reference lookups
  const existingRefs = new Set();
  const baseLen = baseData.length;
  for (let i = 0; i < baseLen; i++) {
    existingRefs.add(baseData[i].caseReference.trim());
  }
  
  const anomalies: DisputeRecord[] = [];
  const newLen = newData.length;
  for (let i = 0; i < newLen; i++) {
    const record = newData[i];
    const ref = record.caseReference.trim();
    if (ref && ref !== 'N/A' && !existingRefs.has(ref)) {
      anomalies.push(record);
    }
  }
  return anomalies;
};

export const crossReferenceOpayo = (anomalies: DisputeRecord[], opayoData: OpayoRow[]): DisputeRecord[] => {
  // Index Opayo data by last4 and rounded amount (in pence)
  const opayoMap = new Map<string, OpayoRow>();
  const opLen = opayoData.length;
  for (let i = 0; i < opLen; i++) {
    const op = opayoData[i];
    const key = `${op.last4}_${Math.round(op.amount * 100)}`;
    if (!opayoMap.has(key)) opayoMap.set(key, op);
  }
  
  const anLen = anomalies.length;
  for (let i = 0; i < anLen; i++) {
    const record = anomalies[i];
    const amt = typeof record.transactionAmount === 'string' 
      ? parseFloat(record.transactionAmount.replace(/[^0-9.-]+/g, ""))
      : Number(record.transactionAmount);
    
    if (isNaN(amt) || record.cardLast4 === 'N/A') {
      record.opayoMatch = 'N/A';
      continue;
    }

    const lookupKey = `${record.cardLast4}_${Math.round(amt * 100)}`;
    const match = opayoMap.get(lookupKey);

    if (match) {
      record.opayoMatch = 'MATCH';
      record.opayoReference = match.reference;
      record.bookingAddress = match.bookingAddress;
      record.transAddress = match.transAddress;
    } else {
      record.opayoMatch = 'NO_MATCH';
    }
  }
  return anomalies;
};

export const crossReferencePenair = (anomalies: DisputeRecord[], penairData: PenairRow[]): DisputeRecord[] => {
  // Index Penair data by Inet Ref
  const penairMap = new Map<string, PenairRow>();
  const penLen = penairData.length;
  for (let i = 0; i < penLen; i++) {
    const p = penairData[i];
    const key = cleanId(p.inetRef);
    if (key && !penairMap.has(key)) penairMap.set(key, p);
  }

  const anLen = anomalies.length;
  for (let i = 0; i < anLen; i++) {
    const record = anomalies[i];
    if (record.opayoMatch !== 'MATCH' || !record.opayoReference) {
      record.penairMatch = 'N/A';
      continue;
    }

    const opRef = cleanId(record.opayoReference);
    const match = penairMap.get(opRef);

    if (match) {
      record.penairMatch = 'MATCH';
      record.folderNumber = match.folderNumber;
      record.travelDate = match.travelDate;
      record.origin = match.origin;
      record.destination = match.destination;
      record.airlineCode = match.airlineCode;
      record.invoiceDate = match.invoiceDate;
      record.returnDate = match.returnDate;
      record.emailId = match.emailId;
    } else {
      record.penairMatch = 'NO_MATCH';
    }
  }
  return anomalies;
};
