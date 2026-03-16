/**
 * CRITICAL: DO NOT USE GOOGLE GEMINI APIS FOR PDF SCANNING OR RECEIPT PARSING.
 * ALL TEXT EXTRACTION MUST BE DONE LOCALLY USING PDF.JS.
 * THIS IS A STRICT USER REQUIREMENT.
 */

import * as pdfjsLib from 'pdfjs-dist';

// Set worker source for pdfjs-dist using Vite's ?url import
// This ensures the worker is bundled correctly and available locally
// @ts-ignore - pdf.worker.mjs?url is a Vite-specific feature
import pdfWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

export const extractTextFromPdf = async (arrayBuffer: ArrayBuffer): Promise<string> => {
  const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
  const pdf = await loadingTask.promise;
  let fullText = '';

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    
    // Sort items by transform[5] (y-coordinate) descending, then transform[4] (x-coordinate) ascending
    const items = textContent.items as any[];
    items.sort((a, b) => {
      if (Math.abs(a.transform[5] - b.transform[5]) < 5) {
        return a.transform[4] - b.transform[4];
      }
      return b.transform[5] - a.transform[5];
    });

    let lastY = -1;
    let pageText = '';
    for (const item of items) {
      if (lastY !== -1 && Math.abs(item.transform[5] - lastY) > 5) {
        pageText += '\n';
      }
      pageText += item.str + ' ';
      lastY = item.transform[5];
    }
    
    fullText += pageText + '\n';
  }

  return fullText;
};
