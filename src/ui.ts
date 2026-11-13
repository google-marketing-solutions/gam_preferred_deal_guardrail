/**
 * Copyright 2026 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     https://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

/**
 * Google Sheets dashboard initialization, formatting, and user interaction handlers.
 */

import {fetchPreferredDeals, pauseDeal} from './gam_service';

/** Target spreadsheet tab name. */
export const SHEET_NAME = 'PD Monitor';

/** Status substring indicating a deal has been paused. */
export const PAUSED_STATUS_KEYWORD = 'PAUSED';

/** 1-based row index of the table header row in the sheet. */
export const HEADER_ROW_INDEX = 3;

/** 1-based row index where Preferred Deal data rows begin. */
export const FIRST_DATA_ROW_INDEX = 4;

const DEFAULT_THRESHOLD_PERCENT = 95.0;

/** Table column header labels. */
export const HEADERS: readonly string[] = [
  'Line Item ID',
  'Deal ID',
  'Line Item Name',
  'Estimated Quantity',
  'Current Delivery',
  'Progress %',
  'Status',
  'Pause Action (Check to Pause)',
];

/** Zero-based column index for the Line Item ID column. */
export const LINE_ITEM_ID_COLUMN_INDEX = 0;

/** Zero-based column index for the Estimated Quantity column. */
export const ESTIMATED_QUANTITY_COLUMN_INDEX = 3;

/** Zero-based column index for the Current Delivery column. */
export const DELIVERED_COLUMN_INDEX = 4;

/** Zero-based column index for the Progress % column. */
export const PROGRESS_COLUMN_INDEX = 5;

/** Zero-based column index for the Status column. */
export const STATUS_COLUMN_INDEX = 6;

const PAUSE_ACTION_COLUMN_INDEX = 7;

/** Parses a cell value into a finite number, returning 0 for blank or non-numeric values. */
export function parseNumericCellValue(cellValue: unknown): number {
  if (typeof cellValue === 'number') {
    return Number.isFinite(cellValue) ? cellValue : 0;
  }
  if (cellValue == null) return 0;
  const normalizedText = String(cellValue).replace(/%/g, '').trim();
  if (normalizedText === '') return 0;
  const parsed = Number(normalizedText);
  return Number.isFinite(parsed) ? parsed : 0;
}

/** Computes the row background hex color based on deal status and delivery progress. */
export function getRowBackgroundColor(
  progressPercent: number,
  threshold: number,
  status: string,
): string {
  if (status.includes(PAUSED_STATUS_KEYWORD)) return '#e6e6e6';
  return progressPercent >= threshold ? '#ffcccc' : '#ffffff';
}

/** Displays a modal UI alert when invoked interactively, or logs in background triggers. */
export function safeAlert(message: string): void {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(`[Background UI Alert]: ${message}`, e);
  }
}

/** Reads and normalizes the configurable delivery threshold percentage from cell E1. */
export function getConfiguredThreshold(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
): number {
  const cellValue = sheet.getRange('E1').getValue();
  if (cellValue == null || cellValue === '') return DEFAULT_THRESHOLD_PERCENT;
  if (typeof cellValue === 'number') {
    if (!Number.isFinite(cellValue) || cellValue <= 0) {
      return DEFAULT_THRESHOLD_PERCENT;
    }
    return cellValue <= 1.0 ? cellValue * 100 : cellValue;
  }

  const rawText = String(cellValue).trim();
  const hasPercentSymbol = rawText.includes('%');
  const numericText = rawText.replace(/%/g, '').trim();
  if (numericText === '') return DEFAULT_THRESHOLD_PERCENT;

  const parsed = Number(numericText);
  if (!Number.isFinite(parsed) || parsed <= 0) return DEFAULT_THRESHOLD_PERCENT;
  return parsed <= 1.0 && !hasPercentSymbol ? parsed * 100 : parsed;
}

/** Re-evaluates row background colors across the sheet based on the cell E1 threshold. */
export function reevaluateAllRowHighlights(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
): void {
  const lastRow = sheet.getLastRow();
  if (lastRow < FIRST_DATA_ROW_INDEX) return;

  const threshold = getConfiguredThreshold(sheet);
  const numDataRows = lastRow - HEADER_ROW_INDEX;
  const rows = sheet
    .getRange(FIRST_DATA_ROW_INDEX, 1, numDataRows, HEADERS.length)
    .getValues();

  for (const [i, rowValues] of rows.entries()) {
    const estimatedQuantity = parseNumericCellValue(
      rowValues[ESTIMATED_QUANTITY_COLUMN_INDEX],
    );
    const deliveredImpressions = parseNumericCellValue(
      rowValues[DELIVERED_COLUMN_INDEX],
    );
    const status = String(rowValues[STATUS_COLUMN_INDEX] ?? '').toUpperCase();
    const progressPercent =
      estimatedQuantity > 0
        ? (deliveredImpressions / estimatedQuantity) * 100
        : parseNumericCellValue(rowValues[PROGRESS_COLUMN_INDEX]);
    const backgroundColor = getRowBackgroundColor(
      progressPercent,
      threshold,
      status,
    );
    sheet
      .getRange(i + FIRST_DATA_ROW_INDEX, 1, 1, HEADERS.length)
      .setBackground(backgroundColor);
  }
}

/** Initializes the spreadsheet dashboard layout and settings header. */
export function setupDashboardLayout(): void {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet =
    spreadsheet.getSheetByName(SHEET_NAME) ??
    spreadsheet.insertSheet(SHEET_NAME);

  sheet
    .getRange('A1')
    .setValue('GAM Network Code:')
    .setFontWeight('bold')
    .setBackground('#f3f3f3');
  const networkCodeCell = sheet.getRange('B1');
  if (!networkCodeCell.getValue()) {
    networkCodeCell.setValue('YOUR_NETWORK_CODE');
  }
  networkCodeCell.setBackground('#fff2cc');

  sheet
    .getRange('D1')
    .setValue('Alert / Auto-Pause Threshold:')
    .setFontWeight('bold')
    .setBackground('#f3f3f3');
  const thresholdCell = sheet.getRange('E1');
  if (!thresholdCell.getValue()) thresholdCell.setValue('95%');
  thresholdCell
    .setFontWeight('bold')
    .setBackground('#e6f4ea')
    .setHorizontalAlignment('center');

  const headerRange = sheet.getRange(HEADER_ROW_INDEX, 1, 1, HEADERS.length);
  headerRange.setValues([[...HEADERS]]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86e8');
  headerRange.setFontColor('#ffffff');
  headerRange.setHorizontalAlignment('center');

  sheet.setFrozenRows(HEADER_ROW_INDEX);
  sheet.autoResizeColumns(1, HEADERS.length);
  safeAlert(
    'Dashboard layout created successfully!\n\n' +
      '- Enter your GAM Network Code in B1.\n' +
      '- Set your Delivery Alert Threshold in E1 (default: 95%).\n' +
      '- Click "2. Retrieve PD Line Items" to load Preferred Deals.',
  );
}

/** Fetches active Preferred Deals from GAM and populates the dashboard table. */
export function retrievePDLineItems(): void {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sheet == null) {
    safeAlert('Please run "1. Setup Dashboard Layout" first.');
    return;
  }

  const networkCode = String(sheet.getRange('B1').getValue() ?? '').trim();
  if (!networkCode) {
    safeAlert('Network Code is missing in cell B1.');
    return;
  }

  const threshold = getConfiguredThreshold(sheet);
  const deals = fetchPreferredDeals(networkCode);
  const lastRow = sheet.getLastRow();
  if (lastRow >= FIRST_DATA_ROW_INDEX) {
    sheet
      .getRange(
        FIRST_DATA_ROW_INDEX,
        1,
        lastRow - HEADER_ROW_INDEX,
        HEADERS.length,
      )
      .clearContent()
      .clearFormat();
  }

  if (deals.length === 0) {
    safeAlert('No active/delivering Preferred Deal Line Items found.');
    return;
  }

  const tableRows: Array<Array<string | number | boolean>> = [];
  const rowsToHighlight: number[] = [];
  const rowsToGrey: number[] = [];

  for (const [i, deal] of deals.entries()) {
    tableRows.push([
      deal.id,
      deal.dealId,
      deal.name,
      deal.estimatedQuantity,
      deal.deliveredImpressions,
      `${deal.progressPercent.toFixed(2)}%`,
      deal.status,
      false,
    ]);
    if (deal.status.includes(PAUSED_STATUS_KEYWORD)) {
      rowsToGrey.push(i + FIRST_DATA_ROW_INDEX);
    } else if (deal.progressPercent >= threshold) {
      rowsToHighlight.push(i + FIRST_DATA_ROW_INDEX);
    }
  }

  sheet
    .getRange(FIRST_DATA_ROW_INDEX, 1, tableRows.length, HEADERS.length)
    .setValues(tableRows)
    .setBackground('#ffffff');
  sheet
    .getRange(
      FIRST_DATA_ROW_INDEX,
      PAUSE_ACTION_COLUMN_INDEX + 1,
      tableRows.length,
      1,
    )
    .insertCheckboxes();

  for (const rowNumber of rowsToHighlight) {
    sheet.getRange(rowNumber, 1, 1, HEADERS.length).setBackground('#ffcccc');
  }
  for (const rowNumber of rowsToGrey) {
    sheet.getRange(rowNumber, 1, 1, HEADERS.length).setBackground('#e6e6e6');
  }

  sheet.autoResizeColumns(1, HEADERS.length);
  safeAlert(
    `Successfully retrieved ${tableRows.length} Preferred Deals (Threshold: ${threshold}%).\n\n` +
      `${rowsToHighlight.length} deal(s) meet or exceed the ${threshold}% threshold.`,
  );
}

/** Pauses all user-checked Preferred Deals in the sheet via the GAM API. */
export function batchPauseSelected(): void {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sheet == null) return;

  const networkCode = String(sheet.getRange('B1').getValue() ?? '').trim();
  if (!networkCode) {
    safeAlert('Network Code is missing in cell B1.');
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW_INDEX) return;

  const rows = sheet
    .getRange(
      FIRST_DATA_ROW_INDEX,
      1,
      lastRow - HEADER_ROW_INDEX,
      HEADERS.length,
    )
    .getValues();
  let pausedCount = 0;

  for (const [i, rowValues] of rows.entries()) {
    const isChecked = Boolean(rowValues[PAUSE_ACTION_COLUMN_INDEX]);
    const dealId = String(rowValues[LINE_ITEM_ID_COLUMN_INDEX] ?? '').trim();
    if (!isChecked || dealId === '') continue;

    const pauseResult = pauseDeal({
      dealId,
      networkCode,
      reason: 'Manual Pause via Sheet',
    });
    if (!pauseResult.success) continue;

    pausedCount++;
    const rowNumber = i + FIRST_DATA_ROW_INDEX;
    sheet
      .getRange(rowNumber, STATUS_COLUMN_INDEX + 1)
      .setValue('PAUSED (Manual)');
    sheet.getRange(rowNumber, PAUSE_ACTION_COLUMN_INDEX + 1).setValue(false);
    sheet.getRange(rowNumber, 1, 1, HEADERS.length).setBackground('#e6e6e6');
  }

  safeAlert(`Successfully paused ${pausedCount} Preferred Deal(s).`);
}
