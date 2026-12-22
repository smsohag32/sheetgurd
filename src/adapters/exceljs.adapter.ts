/**
 * Lazy ExcelJS loader and low-level worksheet utilities shared by the template
 * generator (`sheetguard/template`) and visual exporters (`sheetguard/exporter`).
 *
 * ExcelJS is loaded dynamically so applications that only validate CSVs or use
 * SheetJS for read-only parsing never bundle ExcelJS (~900 KB) unnecessarily.
 */

import type * as ExcelJSNamespace from 'exceljs';

export type ExcelJsModule = typeof ExcelJSNamespace;

/**
 * Dynamically imports `exceljs`, normalizing CJS/ESM default-export interop
 * across Node.js, Vite, and Next.js bundlers.
 */
export async function loadExcelJs(): Promise<ExcelJsModule> {
  try {
    const mod = (await import('exceljs')) as unknown as ExcelJsModule & {
      default?: ExcelJsModule;
    };
    const resolved = mod.default && 'Workbook' in mod.default ? mod.default : mod;
    if (!resolved || typeof resolved.Workbook !== 'function') {
      throw new Error('ExcelJS Workbook constructor not found');
    }
    return resolved;
  } catch (err) {
    const detail = err instanceof Error ? ` (${err.message})` : '';
    throw new Error(
      `sheetguard: Optional peer dependency "exceljs" is required for styled .xlsx templates and exports. Install it with \`pnpm add exceljs\` or \`npm install exceljs\`.${detail}`,
    );
  }
}

/**
 * Converts a 1-based Excel column number into its A1-notation letter (1 -> "A", 27 -> "AA").
 */
export function columnNumberToLetter(colNumber: number): string {
  let n = colNumber;
  let letters = '';
  while (n > 0) {
    const remainder = (n - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/**
 * Writes an ExcelJS Workbook to a portable `Uint8Array` suitable for Node.js
 * streams, Next.js Route Handlers, or browser `new Blob([bytes])` downloads.
 */
export async function workbookToUint8Array(
  workbook: ExcelJSNamespace.Workbook,
): Promise<Uint8Array> {
  const buffer = await workbook.xlsx.writeBuffer();
  if (buffer instanceof Uint8Array) {
    return buffer;
  }
  return new Uint8Array(buffer as ArrayBuffer);
}

/**
 * Sanitizes a worksheet name to satisfy Excel's 31-character limit and forbidden
 * character restrictions (`\ / ? * [ ] :`).
 */
export function sanitizeSheetName(name: string, fallback = 'Sheet1'): string {
  const cleaned = name.replace(/[\\/?*[\]:]/g, '_').trim();
  if (cleaned.length === 0) {
    return fallback;
  }
  return cleaned.slice(0, 31);
}
