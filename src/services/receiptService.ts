/**
 * CRITICAL: DO NOT USE GOOGLE GEMINI APIS FOR PDF SCANNING OR RECEIPT PARSING.
 * ALL PARSING MUST BE DONE LOCALLY USING REGEX AND STRING MANIPULATION.
 * THIS IS A STRICT USER REQUIREMENT.
 */

import { RawReceiptData, ProcessedRow, AmazonItem } from "../types";

/**
 * CRITICAL: DO NOT USE GOOGLE GEMINI APIS FOR PDF SCANNING OR RECEIPT PARSING.
 * ALL PARSING MUST BE DONE LOCALLY USING REGEX AND STRING MANIPULATION.
 * THIS IS A STRICT USER REQUIREMENT.
 */

export const parseAmazonReceiptLocally = (text: string): RawReceiptData => {
  // 1. Basic Info Extraction (Order ID, Date)
  const orderIdMatch = 
    text.match(/Order #\s*([0-9-]{17,})/i) || 
    text.match(/Order ID:\s*([0-9-]{17,})/i) ||
    text.match(/Order Number:\s*([0-9-]{17,})/i);

  const dateMatch = 
    text.match(/Order [Pp]laced\s+([A-Z][a-z]+ \d{1,2}, \d{4})/i) || 
    text.match(/(?:Order Placed|Date|Ordered on):\s*([A-Z][a-z]+ \d{1,2}, \d{4})/i) || 
    text.match(/(\d{1,2} [A-Z][a-z]+ \d{4})/i) ||
    text.match(/Order date\s+([A-Z][a-z]+ \d{1,2}, \d{4})/i);
  
  // 2. Financials Extraction (Positional Logic)
  const subtotalMatch = 
    text.match(/Total before tax:\s*\$?\s*([\d,]+\.\d{2})/i) ||
    text.match(/Item\(s\) Subtotal:\s*\$?\s*([\d,]+\.\d{2})/i) ||
    text.match(/Subtotal:\s*\$?\s*([\d,]+\.\d{2})/i);

  const grandTotalMatch = 
    text.match(/Grand Total:\s*\$?\s*([\d,]+\.\d{2})/i) ||
    text.match(/Order Total:\s*\$?\s*([\d,]+\.\d{2})/i);

  let totalTax = 0;
  let subtotal = 0;

  if (subtotalMatch) {
    subtotal = parseFloat(subtotalMatch[1].replace(/,/g, ''));
  }

  // USER SPECIFIC TAX LOGIC:
  // Tax is always sandwiched between "Total before tax" and "Grand Total".
  // Due to alignment issues in PDFs, the price might appear before or after the label "collected:".
  // We find the first price that appears in the text stream between these two markers.
  if (subtotalMatch && grandTotalMatch) {
    const subtotalIdx = text.indexOf(subtotalMatch[0]);
    const grandTotalIdx = text.indexOf(grandTotalMatch[0]);
    
    if (subtotalIdx !== -1 && grandTotalIdx !== -1 && grandTotalIdx > subtotalIdx) {
      const midSection = text.substring(subtotalIdx + subtotalMatch[0].length, grandTotalIdx);
      // Look for the first price in this specific section
      const midPriceMatch = midSection.match(/\$?\s*([\d,]+\.\d{2})/);
      if (midPriceMatch) {
        totalTax = parseFloat(midPriceMatch[1].replace(/,/g, ''));
      }
    }
  }

  // Fallback for tax if positional logic fails
  if (totalTax === 0) {
    const fallbackTaxMatch = text.match(/(?:Estimated\s+tax\s+to\s+be\s+collected|Tax|Total\s+Tax|Tax\s+Collected):\s*\$?\s*([\d,]+\.\d{2})/i);
    if (fallbackTaxMatch) {
      totalTax = parseFloat(fallbackTaxMatch[1].replace(/,/g, ''));
    }
  }

  const items: AmazonItem[] = [];
  
  /**
   * USER SPECIFIC LOGIC:
   * 1. First item name is after "Grand Total".
   * 2. Item names end with "Sold by".
   * 3. Subsequent items start after the price of the previous item.
   * 4. Final item is before "Back to top".
   */
  
  let currentPos = 0;
  if (grandTotalMatch) {
    const grandTotalIndex = text.indexOf(grandTotalMatch[0]);
    currentPos = grandTotalIndex + grandTotalMatch[0].length;
  } else {
    // Fallback if Grand Total not found: look for "Items Ordered" or start of text
    const itemsOrderedIndex = text.search(/Items Ordered|Description|Details/i);
    currentPos = itemsOrderedIndex !== -1 ? itemsOrderedIndex + 15 : 0;
  }

  const backToTopIndex = text.indexOf("Back to top");
  const effectiveEndIndex = backToTopIndex !== -1 ? backToTopIndex : text.length;

  // Helper to clean item names
  const cleanItemName = (name: string): string => {
    return name
      .replace(/^\s*1 of:\s*/i, '')
      .replace(/Qty:\s*\d+/i, '')
      .replace(/Condition:\s*[^\n]*/gi, '')
      .replace(/Delivered\s+[A-Z][a-z]+\s+\d+[^\n]*/gi, '')
      .replace(/Delivered\s+today[^\n]*/gi, '')
      .replace(/(Your\s+)?package\s+was\s+left[^\n]*/gi, '')
      .replace(/Package\s+was\s+handed\s+to[^\n]*/gi, '')
      .replace(/Return\s+window\s+closed\s+on[^\n]*/gi, '')
      .replace(/Supplied\s+by:\s*[^\n]*/gi, '')
      .replace(/Track\s+package/gi, '')
      .replace(/Buy\s+it\s+again/gi, '')
      .replace(/View\s+order\s+details/gi, '')
      .replace(/Get\s+product\s+support/gi, '')
      .replace(/Write\s+a\s+product\s+review/gi, '')
      .replace(/\s+/g, ' ')
      .trim();
  };

  while (currentPos < effectiveEndIndex) {
    const soldByIndex = text.toLowerCase().indexOf("sold by:", currentPos);
    
    // If no more "Sold by", or it's past our end marker, we're done
    if (soldByIndex === -1 || soldByIndex > effectiveEndIndex) break;

    // The item name is between our current position and "Sold by"
    let rawName = text.substring(currentPos, soldByIndex).trim();
    const name = cleanItemName(rawName);

    // Now find the price for this item. It's the first price after "Sold by"
    const remainingText = text.substring(soldByIndex);
    const priceRegex = /\$?([\d,]+\.\d{2})/;
    const priceMatch = remainingText.match(priceRegex);

    if (priceMatch) {
      const price = parseFloat(priceMatch[1].replace(/,/g, ''));
      if (name.length > 2) {
        items.push({ name, price });
      }

      // Update currentPos to after this price for the next iteration
      const priceIndexInRemaining = remainingText.indexOf(priceMatch[0]);
      currentPos = soldByIndex + priceIndexInRemaining + priceMatch[0].length;
    } else {
      // Safety break
      break;
    }
  }

  // Final Fallback: if the specific logic failed, try the old regex-based approach
  if (items.length === 0) {
    const globalPriceMatches = text.matchAll(/([A-Za-z0-9][^\n$]{5,})\s+\$?\s*([\d,]+\.\d{2})/g);
    for (const match of globalPriceMatches) {
      const rawName = match[1].trim();
      const name = cleanItemName(rawName);

      const price = parseFloat(match[2].replace(/,/g, ''));
      const labelsToSkip = ['subtotal', 'total', 'tax', 'shipping', 'handling', 'balance', 'grand', 'order', 'placed', 'invoice', 'payment'];
      if (name.length > 3 && !labelsToSkip.some(l => name.toLowerCase().includes(l))) {
        items.push({ name, price });
      }
    }
  }

  const orderId = orderIdMatch ? orderIdMatch[1] : `UNKNOWN-${Math.random().toString(36).substring(7)}`;
  const date = dateMatch ? dateMatch[1] : new Date().toLocaleDateString();
  const finalSubtotal = subtotal > 0 ? subtotal : items.reduce((acc, item) => acc + item.price, 0);

  return {
    orderId,
    date,
    subtotal: finalSubtotal,
    totalTax,
    items
  };
};

export const SCHEDULE_C_CATEGORIES = [
  "Advertising",
  "Car and truck expenses",
  "Commissions and fees",
  "Contract labor",
  "Depletion",
  "Depreciation",
  "Employee benefit programs",
  "Insurance",
  "Interest",
  "Legal and professional services",
  "Office expense",
  "Pension and profit-sharing plans",
  "Rent or lease",
  "Repairs and maintenance",
  "Supplies",
  "Taxes and licenses",
  "Travel and meals",
  "Utilities",
  "Wages",
  "Other expenses",
  "Personal"
];

export const processAmazonReceiptWithTotals = (
  data: RawReceiptData,
  fileId: string
): ProcessedRow[] => {
  const { orderId, date, totalTax, subtotal, items } = data;
  const processedRows: ProcessedRow[] = [];
  let grandTotalAccumulator = 0;

  // 1. Process individual items
  items.forEach((item, index) => {
    const rawPrice = Number(item.price || 0);

    // Pro-rate the tax: (raw_price / subtotal) * total_tax
    const itemTax = subtotal > 0 ? Number(((rawPrice / subtotal) * totalTax).toFixed(2)) : 0;
    const itemTotal = Number((rawPrice + itemTax).toFixed(2));

    processedRows.push({
      id: `${fileId}-${orderId}-item-${index}`,
      fileId,
      date,
      orderId,
      itemName: item.name,
      price: rawPrice,
      tax: itemTax,
      total: itemTotal,
      eligibleExpense: itemTotal, // Default to business
      category: "Office expense",
      businessPurpose: "",
      notes: "Total calculated as the sum of pro-rated item costs for business-categorized lines.",
    });

    grandTotalAccumulator += itemTotal;
  });

  // 2. Add the "Order Total" summary row
  processedRows.push({
    id: `${fileId}-${orderId}-summary`,
    fileId,
    date,
    orderId,
    itemName: "--- ORDER TOTAL ---",
    price: subtotal,
    tax: totalTax,
    total: Number(grandTotalAccumulator.toFixed(2)),
    eligibleExpense: Number(grandTotalAccumulator.toFixed(2)), // Initial assumption
    category: "SUMMARY",
    notes: "Order summary row",
  });

  return processedRows;
};
