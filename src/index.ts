/**
 * Built-in plugin — xlsx-reader.
 *
 * Extracts text and structured data from .xlsx, .xls, .csv artefacts
 * using SheetJS (`xlsx`). Each sheet becomes a logical section in the
 * extracted text and a typed record array in the structured JSON.
 *
 * Dependency: `xlsx` (~700KB).
 */

import type { ArtefactInput, MeetingHubPlugin, PluginResult } from '@swarmai/meeting-hub-sdk';

interface SheetExtraction {
  name: string;
  rows: Record<string, string | number | boolean | null>[];
  rowCount: number;
}

export const xlsxReader: MeetingHubPlugin = {
  manifest: {
    id: 'xlsx-reader',
    version: '1.0.0',
    description: 'Extract sheets, headers, and cell values from .xlsx / .xls / .csv artefacts.',
    author: 'SwarmAI Meeting Hub built-in',
    handles: ['artefact-shared'],
    mimeTypes: [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/vnd.ms-excel',
      'text/csv',
    ],
    fileExtensions: ['.xlsx', '.xls', '.csv'],
    trusted: true,
    configSchema: {
      type: 'object',
      properties: {
        maxSheets: { type: 'number', default: 50 },
        maxRowsPerSheet: { type: 'number', default: 5000 },
      },
    },
  },

  init() {
    /* no-op */
  },

  async onArtefactShared(input: ArtefactInput): Promise<PluginResult> {
    const { fetchBytes, logger, label, config } = input;
    const maxSheets = (config.maxSheets as number | undefined) ?? 50;
    const maxRowsPerSheet = (config.maxRowsPerSheet as number | undefined) ?? 5000;

    let xlsx: typeof import('xlsx');
    try {
      xlsx = await import('xlsx');
    } catch (err) {
      logger.error('xlsx import failed; install dependency', {
        error: err instanceof Error ? err.message : String(err),
      });
      return { warnings: ['xlsx not installed'] };
    }

    const bytes = await fetchBytes();
    let workbook: ReturnType<typeof xlsx.read>;
    try {
      workbook = xlsx.read(bytes, { type: 'buffer' });
    } catch (err) {
      return { warnings: [`Workbook parse failed: ${err instanceof Error ? err.message : String(err)}`] };
    }

    const sheetNames = workbook.SheetNames.slice(0, maxSheets);
    const sheets: SheetExtraction[] = [];
    const textParts: string[] = [];

    for (const name of sheetNames) {
      const sheet = workbook.Sheets[name];
      if (!sheet) continue;
      const rows = xlsx.utils.sheet_to_json<Record<string, string | number | boolean | null>>(sheet, {
        defval: null,
        raw: false,
      });
      const truncated = rows.slice(0, maxRowsPerSheet);
      sheets.push({ name, rows: truncated, rowCount: rows.length });
      textParts.push(`## Sheet: ${name}\n${stringifySheet(truncated)}`);
    }

    const skipped = workbook.SheetNames.length - sheetNames.length;
    const warnings: string[] = [];
    if (skipped > 0) warnings.push(`${skipped} sheet(s) beyond cap not indexed`);

    return {
      extractedText: textParts.join('\n\n'),
      extractedJson: { sheets },
      pageCount: sheets.length,
      summary: `Spreadsheet "${label ?? 'untitled'}" indexed: ${sheets.length} sheet(s), ${sheets.reduce((acc, s) => acc + s.rows.length, 0)} rows.`,
      ...(warnings.length > 0 ? { warnings } : {}),
    };
  },
};

function stringifySheet(rows: Record<string, string | number | boolean | null>[]): string {
  if (rows.length === 0) return '(empty)';
  const headers = Object.keys(rows[0]!);
  const lines = [
    headers.join(' | '),
    headers.map(() => '---').join(' | '),
    ...rows.map((r) => headers.map((h) => formatCell(r[h])).join(' | ')),
  ];
  return lines.join('\n');
}

function formatCell(v: string | number | boolean | null | undefined): string {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\|/g, '\\|');
}
