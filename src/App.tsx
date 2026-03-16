/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useMemo } from 'react';
import { useDropzone } from 'react-dropzone';
import { 
  FileText, 
  Upload, 
  Download, 
  Trash2, 
  CheckCircle2, 
  AlertCircle, 
  Loader2,
  Table as TableIcon,
  Filter,
  Search,
  ChevronRight,
  ChevronDown
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

import { ReceiptFile, ProcessedRow, RawReceiptData } from './types';
// CRITICAL: DO NOT USE GOOGLE GEMINI APIS FOR PDF SCANNING. ALL PARSING IS LOCAL.
import { parseAmazonReceiptLocally, processAmazonReceiptWithTotals, SCHEDULE_C_CATEGORIES } from './services/receiptService';
import { extractTextFromPdf } from './services/pdfService';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [files, setFiles] = useState<ReceiptFile[]>([]);
  const [processedRows, setProcessedRows] = useState<ProcessedRow[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [categoryFilter, setCategoryFilter] = useState<string>('ALL');
  const [isSidebarVisible, setIsSidebarVisible] = useState(true);

  const onDrop = useCallback((acceptedFiles: File[]) => {
    const newFiles = acceptedFiles.map(file => ({
      id: Math.random().toString(36).substring(7),
      file,
      status: 'pending' as const
    }));
    setFiles(prev => [...prev, ...newFiles]);
  }, []);
  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: { 'application/pdf': ['.pdf'] }
  } as any);

  const processFiles = async () => {
    setIsProcessing(true);
    const pendingFiles = files.filter(f => f.status === 'pending');
    
    for (const fileObj of pendingFiles) {
      setFiles(prev => prev.map(f => f.id === fileObj.id ? { ...f, status: 'processing' } : f));
      
      try {
        const arrayBuffer = await fileObj.file.arrayBuffer();
        const extractedText = await extractTextFromPdf(arrayBuffer);
        const rawData = parseAmazonReceiptLocally(extractedText);
        const rows = processAmazonReceiptWithTotals(rawData, fileObj.id);
        
        setProcessedRows(prev => [...prev, ...rows]);
        setFiles(prev => prev.map(f => f.id === fileObj.id ? { ...f, status: 'completed', data: rawData } : f));
      } catch (error) {
        console.error(`Error processing ${fileObj.file.name}:`, error);
        setFiles(prev => prev.map(f => f.id === fileObj.id ? { ...f, status: 'error', error: String(error) } : f));
      }
    }
    setIsProcessing(false);
  };

  const removeFile = (id: string) => {
    setProcessedRows(prev => prev.filter(row => row.fileId !== id));
    setFiles(prev => prev.filter(f => f.id !== id));
  };

  const updateCategory = (rowId: string, category: string) => {
    setProcessedRows(prev => prev.map(row => {
      if (row.id === rowId) {
        const isPersonal = category === 'Personal';
        return { 
          ...row, 
          category, 
          eligibleExpense: isPersonal ? 0 : row.total,
          notes: isPersonal ? "Personal expense - not eligible" : "Total calculated as the sum of pro-rated item costs for business-categorized lines."
        };
      }
      return row;
    }));
  };

  const updateOtherDescription = (rowId: string, description: string) => {
    setProcessedRows(prev => prev.map(row => row.id === rowId ? { ...row, otherDescription: description } : row));
  };

  const updateBusinessPurpose = (rowId: string, purpose: string) => {
    setProcessedRows(prev => prev.map(row => row.id === rowId ? { ...row, businessPurpose: purpose } : row));
  };

  const exportToExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Amazon Receipts');

    // Define columns
    worksheet.columns = [
      { header: 'Date', key: 'date', width: 15 },
      { header: 'Order ID', key: 'orderId', width: 25 },
      { header: 'Item Name', key: 'itemName', width: 40 },
      { header: 'Price', key: 'price', width: 12 },
      { header: 'Tax', key: 'tax', width: 12 },
      { header: 'Total', key: 'total', width: 12 },
      { header: 'Eligible Business Expense', key: 'eligibleExpense', width: 25 },
      { header: 'Category', key: 'category', width: 20 },
      { header: 'Other Description', key: 'otherDescription', width: 30 },
      { header: 'Business Purpose', key: 'businessPurpose', width: 40 },
      { header: 'Notes', key: 'notes', width: 50 },
    ];

    // Style the header row
    const headerRow = worksheet.getRow(1);
    headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Helvetica' };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF141414' }
    };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };

    // Add data rows (using filteredRows which is already sorted)
    filteredRows.forEach(row => {
      const excelRow = worksheet.addRow({
        date: row.date,
        orderId: row.orderId,
        itemName: row.itemName,
        price: row.price,
        tax: row.tax,
        total: row.total,
        eligibleExpense: row.eligibleExpense,
        category: row.category,
        otherDescription: row.otherDescription || '',
        businessPurpose: row.businessPurpose || '',
        notes: row.notes
      });

      // Apply currency formatting
      ['D', 'E', 'F', 'G'].forEach(col => {
        excelRow.getCell(col).numFmt = '"$"#,##0.00';
      });

      // Style summary rows differently
      if (row.category === 'SUMMARY') {
        excelRow.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF5F5F3' }
        };
        excelRow.font = { bold: true };
      }
    });

    // Add Grand Total row
    const totalRow = worksheet.addRow({
      itemName: 'GRAND TOTAL ELIGIBLE EXPENSES',
      eligibleExpense: grandTotalEligible,
      notes: 'Auditor Summary Row'
    });
    
    totalRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF141414' }
    };
    totalRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    totalRow.getCell('G').numFmt = '"$"#,##0.00';

    // Add borders to all cells
    worksheet.eachRow((row) => {
      row.eachCell((cell) => {
        cell.border = {
          top: { style: 'thin', color: { argb: 'FF141414' } },
          left: { style: 'thin', color: { argb: 'FF141414' } },
          bottom: { style: 'thin', color: { argb: 'FF141414' } },
          right: { style: 'thin', color: { argb: 'FF141414' } }
        };
      });
    });

    // Write to buffer and save
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Amazon_Receipts_Export_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const filteredRows = useMemo(() => {
    return [...processedRows]
      .sort((a, b) => {
        const dateA = new Date(a.date).getTime();
        const dateB = new Date(b.date).getTime();
        if (dateA !== dateB) return dateA - dateB;
        
        // If same date, keep order items together and summary at the end
        if (a.orderId !== b.orderId) return a.orderId.localeCompare(b.orderId);
        if (a.category === 'SUMMARY') return 1;
        if (b.category === 'SUMMARY') return -1;
        return 0;
      })
      .filter(row => {
        const matchesSearch = row.itemName.toLowerCase().includes(searchTerm.toLowerCase()) || 
                              row.orderId.toLowerCase().includes(searchTerm.toLowerCase());
        const matchesCategory = categoryFilter === 'ALL' || row.category === categoryFilter;
        return matchesSearch && matchesCategory;
      });
  }, [processedRows, searchTerm, categoryFilter]);

  const categories = ['ALL', ...SCHEDULE_C_CATEGORIES];

  const grandTotalEligible = useMemo(() => {
    return processedRows
      .filter(r => r.category !== 'SUMMARY')
      .reduce((acc, r) => acc + r.eligibleExpense, 0);
  }, [processedRows]);

  return (
    <div className="min-h-screen bg-[#E4E3E0] text-[#141414] font-sans p-4 md:p-8">
      <header className="max-w-[1600px] mx-auto mb-12 flex flex-col md:flex-row md:items-end justify-between gap-6">
        <div>
          <h1 className="text-4xl font-bold tracking-tighter uppercase mb-2">Amazon Receipt Parser</h1>
          <div className="flex items-center gap-3">
            <p className="text-sm font-mono opacity-60 italic">v1.0.0 // TAX_TOOL_PRO_RATA_LOGIC</p>
            <span className="flex items-center gap-1 text-[10px] font-bold uppercase bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded-full border border-emerald-200">
              <CheckCircle2 size={10} /> 100% Local Processing
            </span>
          </div>
        </div>
        <div className="flex gap-3">
          <button 
            onClick={() => setIsSidebarVisible(!isSidebarVisible)}
            className="flex items-center gap-2 bg-white border border-[#141414] text-[#141414] px-6 py-3 rounded-none hover:bg-[#F5F5F3] transition-all uppercase text-xs font-bold tracking-widest"
          >
            {isSidebarVisible ? 'Hide Sidebar' : 'Show Sidebar'}
          </button>
          <button 
            onClick={exportToExcel}
            disabled={processedRows.length === 0}
            className="flex items-center gap-2 bg-[#141414] text-[#E4E3E0] px-6 py-3 rounded-none hover:bg-opacity-90 transition-all disabled:opacity-30 disabled:cursor-not-allowed uppercase text-xs font-bold tracking-widest"
          >
            <Download size={16} />
            Export XLSX
          </button>
        </div>
      </header>

      <main className="max-w-[1600px] mx-auto grid grid-cols-1 lg:grid-cols-12 gap-8">
        {/* Left Column: Upload & Files */}
        {isSidebarVisible && (
          <div className="lg:col-span-3 space-y-6">
            <section className="bg-white border border-[#141414] p-6">
              <h2 className="text-xs font-bold uppercase tracking-widest mb-4 flex items-center gap-2">
                <Upload size={14} /> 01. Upload Receipts
              </h2>
              
              <div className="mb-4 p-3 bg-emerald-50 border border-emerald-200 text-emerald-900 rounded-none">
                <div className="flex gap-2 items-start">
                  <CheckCircle2 size={14} className="mt-0.5 shrink-0" />
                  <p className="text-[10px] font-medium leading-tight">
                    <span className="font-bold uppercase block mb-1">Privacy Guarantee</span>
                    All processing happens locally in your browser. Your receipts are never uploaded to a server, ensuring your data remains private and secure from fraud.
                  </p>
                </div>
              </div>

              <div 
                {...getRootProps()} 
                className={cn(
                  "border-2 border-dashed border-[#141414] border-opacity-20 p-8 text-center cursor-pointer transition-all",
                  isDragActive && "border-opacity-100 bg-[#F5F5F3]"
                )}
              >
                <input {...getInputProps()} />
                <div className="flex flex-col items-center gap-3">
                  <FileText className="opacity-40" size={32} />
                  <p className="text-sm font-medium">Drag PDFs here or click to browse</p>
                  <p className="text-[10px] uppercase opacity-40 font-bold">Multiple files supported</p>
                </div>
              </div>

              {files.length > 0 && (
                <div className="mt-6 space-y-3">
                  <div className="flex justify-between items-center mb-2">
                    <span className="text-[10px] font-bold uppercase opacity-40">Queue ({files.length})</span>
                    <button 
                      onClick={processFiles}
                      disabled={isProcessing || !files.some(f => f.status === 'pending')}
                      className="text-[10px] font-bold uppercase underline hover:opacity-70 disabled:opacity-30"
                    >
                      {isProcessing ? 'Processing...' : 'Run Parser'}
                    </button>
                  </div>
                  <div className="max-h-60 overflow-y-auto space-y-2 pr-2">
                    <AnimatePresence>
                      {files.map(file => (
                        <motion.div 
                          key={file.id}
                          initial={{ opacity: 0, x: -10 }}
                          animate={{ opacity: 1, x: 0 }}
                          exit={{ opacity: 0, x: 10 }}
                          className="flex items-center justify-between p-3 bg-[#F5F5F3] border border-[#141414] border-opacity-5 text-xs"
                        >
                          <div className="flex items-center gap-3 truncate">
                            {file.status === 'processing' ? (
                              <Loader2 size={14} className="animate-spin" />
                            ) : file.status === 'completed' ? (
                              <CheckCircle2 size={14} className="text-emerald-600" />
                            ) : file.status === 'error' ? (
                              <AlertCircle size={14} className="text-red-600" />
                            ) : (
                              <FileText size={14} className="opacity-40" />
                            )}
                            <span className="truncate font-mono">{file.file.name}</span>
                          </div>
                          <button onClick={() => removeFile(file.id)} className="opacity-40 hover:opacity-100 transition-opacity">
                            <Trash2 size={14} />
                          </button>
                        </motion.div>
                      ))}
                    </AnimatePresence>
                  </div>
                </div>
              )}
            </section>

            <section className="bg-[#141414] text-[#E4E3E0] p-6">
              <h2 className="text-[10px] font-bold uppercase tracking-widest mb-4 opacity-60">Logic Overview</h2>
              <div className="space-y-4 font-mono text-[11px] leading-relaxed opacity-80">
                <p>1. Local parser extracts raw data from PDF (No external APIs used).</p>
                <p>2. Tax is pro-rated per item: <br/> <span className="text-emerald-400">(price / subtotal) * total_tax</span></p>
                <p>3. Summary row generated for reconciliation.</p>
                <p>4. Manual classification for tax categories.</p>
              </div>
            </section>
          </div>
        )}

        {/* Right Column: Data Grid */}
        <div className={cn(isSidebarVisible ? "lg:col-span-9" : "lg:col-span-12")}>
          <section className="bg-white border border-[#141414] h-full flex flex-col">
            <div className="p-6 border-b border-[#141414] flex flex-col md:flex-row gap-4 justify-between items-center">
              <h2 className="text-xs font-bold uppercase tracking-widest flex items-center gap-2">
                <TableIcon size={14} /> 02. Organize Data
              </h2>
              
              <div className="flex gap-4 w-full md:w-auto">
                <div className="relative flex-1 md:w-64">
                  <Search className="absolute left-3 top-1/2 -translate-y-1/2 opacity-30" size={14} />
                  <input 
                    type="text" 
                    placeholder="Search items or orders..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="w-full pl-9 pr-4 py-2 bg-[#F5F5F3] border-none text-xs focus:ring-1 focus:ring-[#141414] transition-all"
                  />
                </div>
                <div className="relative">
                  <Filter className="absolute left-3 top-1/2 -translate-y-1/2 opacity-30" size={14} />
                  <select 
                    value={categoryFilter}
                    onChange={(e) => setCategoryFilter(e.target.value)}
                    className="pl-9 pr-8 py-2 bg-[#F5F5F3] border-none text-xs appearance-none focus:ring-1 focus:ring-[#141414] cursor-pointer"
                  >
                    {categories.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
              </div>
            </div>

            <div className="flex-1 overflow-auto max-h-[70vh]">
              {processedRows.length === 0 ? (
                <div className="h-full flex flex-col items-center justify-center opacity-20 py-20">
                  <TableIcon size={48} className="mb-4" />
                  <p className="text-sm uppercase font-bold tracking-widest">No data processed yet</p>
                </div>
              ) : (
                <table className="w-full text-left border-collapse">
                  <thead className="sticky top-0 z-20">
                    <tr className="border-b border-[#141414] text-[10px] font-bold uppercase tracking-widest bg-white">
                      <th className="px-6 py-4 bg-white opacity-40">Date</th>
                      <th className="px-6 py-4 bg-white opacity-40">Order ID</th>
                      <th className="px-6 py-4 bg-white opacity-40">Item Name</th>
                      <th className="px-6 py-4 bg-white opacity-40 text-right">Price</th>
                      <th className="px-6 py-4 bg-white opacity-40 text-right">Tax</th>
                      <th className="px-6 py-4 bg-white opacity-40 text-right">Total</th>
                      <th className="px-6 py-4 bg-white opacity-40 text-right">Eligible Exp.</th>
                      <th className="px-6 py-4 bg-white opacity-40">Business Purpose</th>
                      <th className="px-6 py-4 bg-white opacity-40">Category</th>
                    </tr>
                  </thead>
                  <tbody className="text-xs font-mono">
                    {filteredRows.map((row) => (
                      <tr 
                        key={row.id} 
                        className={cn(
                          "border-b border-[#141414] border-opacity-5 hover:bg-[#F5F5F3] transition-colors",
                          row.category === 'SUMMARY' ? "bg-[#F5F5F3] font-bold border-t-2 border-[#141414] border-opacity-10" : ""
                        )}
                      >
                        <td className="px-6 py-4 whitespace-nowrap">{row.date}</td>
                        <td className="px-6 py-4 whitespace-nowrap opacity-60">{row.orderId}</td>
                        <td className="px-6 py-4 max-w-xs">
                          <div className="font-bold truncate" title={row.itemName}>{row.itemName}</div>
                          {row.category === 'Other expenses' && (
                            <div className="mt-2">
                              <label className="text-[9px] uppercase opacity-50 block mb-1">Manual Description:</label>
                              <input 
                                type="text"
                                placeholder="Enter description..."
                                value={row.otherDescription || ''}
                                onChange={(e) => updateOtherDescription(row.id, e.target.value)}
                                className="w-full bg-white border border-[#141414] border-opacity-20 px-2 py-1 text-[10px] focus:ring-1 focus:ring-[#141414]"
                              />
                            </div>
                          )}
                        </td>
                        <td className="px-6 py-4 text-right">${row.price.toFixed(2)}</td>
                        <td className="px-6 py-4 text-right text-emerald-600">${row.tax.toFixed(2)}</td>
                        <td className="px-6 py-4 text-right font-bold">${row.total.toFixed(2)}</td>
                        <td className="px-6 py-4 text-right font-bold text-emerald-700">
                          {row.category === 'SUMMARY' ? (
                            <span className="opacity-40">-</span>
                          ) : (
                            `$${row.eligibleExpense.toFixed(2)}`
                          )}
                        </td>
                        <td className="px-6 py-4">
                          {row.category !== 'SUMMARY' && (
                            <div className="flex flex-col gap-1">
                              <input 
                                type="text"
                                placeholder="Label purpose..."
                                value={row.businessPurpose || ''}
                                onChange={(e) => updateBusinessPurpose(row.id, e.target.value)}
                                className="w-full bg-white border border-[#141414] border-opacity-10 px-2 py-1 text-[10px] focus:ring-1 focus:ring-[#141414]"
                              />
                            </div>
                          )}
                        </td>
                        <td className="px-6 py-4">
                          {row.category === 'SUMMARY' ? (
                            <div className="flex flex-col gap-1 py-1">
                              <span className="text-[10px] font-bold uppercase text-[#141414]">Order Summary</span>
                              <div className="text-[10px] space-y-0.5">
                                <div className="flex justify-between gap-4">
                                  <span className="opacity-50">Total Paid:</span>
                                  <span>${row.total.toFixed(2)}</span>
                                </div>
                                <div className="flex justify-between gap-4 text-emerald-700 font-bold">
                                  <span className="opacity-50">Deductible:</span>
                                  <span>${processedRows
                                    .filter(r => r.orderId === row.orderId && r.category !== 'SUMMARY')
                                    .reduce((acc, r) => acc + r.eligibleExpense, 0).toFixed(2)}</span>
                                </div>
                              </div>
                            </div>
                          ) : (
                            <div className="flex flex-col gap-1">
                              <select 
                                value={row.category}
                                onChange={(e) => updateCategory(row.id, e.target.value)}
                                className="bg-white border border-[#141414] border-opacity-10 px-2 py-1 text-[10px] font-bold uppercase focus:ring-1 focus:ring-[#141414] cursor-pointer w-full"
                              >
                                {SCHEDULE_C_CATEGORIES.map(c => (
                                  <option key={c} value={c}>{c}</option>
                                ))}
                              </select>
                            </div>
                          )}
                        </td>
                      </tr>
                    ))}
                    {/* Auditor Row */}
                    {processedRows.length > 0 && categoryFilter === 'ALL' && !searchTerm && (
                      <tr className="bg-[#141414] text-[#E4E3E0] font-bold">
                        <td colSpan={6} className="px-6 py-6 text-right uppercase tracking-widest text-sm">
                          Grand Total Eligible Expenses
                        </td>
                        <td className="px-6 py-6 text-right text-sm">
                          ${grandTotalEligible.toFixed(2)}
                        </td>
                        <td className="px-6 py-6 text-[9px] opacity-60 uppercase italic">
                          Auditor Summary Row
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              )}
            </div>

            {processedRows.length > 0 && (
              <div className="p-4 bg-[#F5F5F3] border-t border-[#141414] flex justify-between items-center text-[10px] font-bold uppercase tracking-widest opacity-60">
                <span>Showing {filteredRows.length} of {processedRows.length} entries</span>
                <div className="flex gap-4">
                  <span>Total Net: ${filteredRows.reduce((acc, r) => acc + r.price, 0).toFixed(2)}</span>
                  <span>Total Tax: ${filteredRows.reduce((acc, r) => acc + r.tax, 0).toFixed(2)}</span>
                  <span className="text-[#141414]">Grand Total: ${filteredRows.reduce((acc, r) => acc + r.total, 0).toFixed(2)}</span>
                </div>
              </div>
            )}
          </section>
        </div>
      </main>

      <footer className="max-w-[1600px] mx-auto mt-12 pt-8 border-t border-[#141414] border-opacity-10 flex justify-between items-center">
        <p className="text-[10px] font-mono opacity-40 uppercase tracking-widest">© 2026 Amazon Receipt Tax Parser // Secure Extraction</p>
        <div className="flex gap-6 opacity-40">
          <a href="#" className="text-[10px] font-bold uppercase tracking-widest hover:opacity-100 transition-opacity">Documentation</a>
          <a href="#" className="text-[10px] font-bold uppercase tracking-widest hover:opacity-100 transition-opacity">Privacy</a>
        </div>
      </footer>
    </div>
  );
}
