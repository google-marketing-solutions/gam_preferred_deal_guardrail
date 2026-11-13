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
 * Main Google Apps Script entry points for the GAM Preferred Deal Guardrail.
 */

import {
  autoPauseHighDeliveryDeals,
  createHourlyTrigger,
  disableHourlyTrigger,
} from './automation';
import {
  batchPauseSelected,
  DELIVERED_COLUMN_INDEX,
  ESTIMATED_QUANTITY_COLUMN_INDEX,
  FIRST_DATA_ROW_INDEX,
  getConfiguredThreshold,
  getRowBackgroundColor,
  HEADERS,
  parseNumericCellValue,
  PROGRESS_COLUMN_INDEX,
  reevaluateAllRowHighlights,
  retrievePDLineItems,
  setupDashboardLayout,
  SHEET_NAME,
  STATUS_COLUMN_INDEX,
} from './ui';

const SETTINGS_ROW_INDEX = 1;
const THRESHOLD_COLUMN_INDEX = 5;

/** Initializes the custom "GAM Preferred Deals" menu when the spreadsheet opens. */
export function onOpen(): void {
  try {
    SpreadsheetApp.getUi()
      .createMenu('🎯 GAM Preferred Deals')
      .addItem('1. Setup Dashboard Layout', 'setupDashboardLayout')
      .addItem('2. Retrieve PD Line Items', 'retrievePDLineItems')
      .addItem('3. Pause Selected Deals', 'batchPauseSelected')
      .addSeparator()
      .addItem('⏱️ Enable Hourly Auto-Pause', 'createHourlyTrigger')
      .addItem('🛑 Disable Hourly Auto-Pause', 'disableHourlyTrigger')
      .addToUi();
  } catch (e) {
    Logger.log('getUi() not available in current execution context:', e);
  }
}

/** Recalculates progress percentage and row highlight colors when cells are edited. */
export function onEdit(event?: GoogleAppsScript.Events.SheetsOnEdit): void {
  try {
    if (event?.range == null) return;
    const sheet = event.range.getSheet();
    if (sheet.getName() !== SHEET_NAME) return;

    const row = event.range.getRow();
    const column = event.range.getColumn();
    if (row === SETTINGS_ROW_INDEX) {
      if (column === THRESHOLD_COLUMN_INDEX) reevaluateAllRowHighlights(sheet);
      return;
    }
    if (row < FIRST_DATA_ROW_INDEX || column !== DELIVERED_COLUMN_INDEX + 1) {
      return;
    }

    const deliveredImpressions = parseNumericCellValue(event.range.getValue());
    const estimatedQuantity = parseNumericCellValue(
      sheet.getRange(row, ESTIMATED_QUANTITY_COLUMN_INDEX + 1).getValue(),
    );
    if (estimatedQuantity <= 0) return;

    const status = String(
      sheet.getRange(row, STATUS_COLUMN_INDEX + 1).getValue() ?? '',
    ).toUpperCase();
    const threshold = getConfiguredThreshold(sheet);
    const progressPercent = (deliveredImpressions / estimatedQuantity) * 100;

    sheet
      .getRange(row, PROGRESS_COLUMN_INDEX + 1)
      .setValue(`${progressPercent.toFixed(2)}%`);
    sheet
      .getRange(row, 1, 1, HEADERS.length)
      .setBackground(getRowBackgroundColor(progressPercent, threshold, status));
  } catch (e) {
    Logger.log('onEdit error:', e);
  }
}

// Export to global scope for Apps Script. The underscore-prefixed names are
// bridged to the top-level `function <name>()` declarations by the
// --output_wrapper flag in the BUILD file, so that Apps Script V8's static
// source parser can discover triggers and menu callbacks without shadowing the
// runtime exports. See go/appsscript-jscompiler-recommended-flags.
if (typeof goog !== 'undefined' && goog.exportSymbol) {
  goog.exportSymbol('_onOpen', onOpen);
  goog.exportSymbol('_onEdit', onEdit);
  goog.exportSymbol('_setupDashboardLayout', setupDashboardLayout);
  goog.exportSymbol('_retrievePDLineItems', retrievePDLineItems);
  goog.exportSymbol('_batchPauseSelected', batchPauseSelected);
  goog.exportSymbol('_autoPauseHighDeliveryDeals', autoPauseHighDeliveryDeals);
  goog.exportSymbol('_createHourlyTrigger', createHourlyTrigger);
  goog.exportSymbol('_disableHourlyTrigger', disableHourlyTrigger);
}
