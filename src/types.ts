export interface AmazonItem {
  name: string;
  price: number;
}

export interface RawReceiptData {
  orderId: string;
  date: string;
  totalTax: number;
  subtotal: number;
  items: AmazonItem[];
}

export interface ProcessedRow {
  date: string;
  orderId: string;
  itemName: string;
  price: number;
  tax: number;
  total: number;
  category: string;
  otherDescription?: string;
  businessPurpose?: string;
  eligibleExpense: number;
  notes: string;
  id: string;
  fileId: string;
}

export interface ReceiptFile {
  id: string;
  file: File;
  status: 'pending' | 'processing' | 'completed' | 'error';
  data?: RawReceiptData;
  error?: string;
}
