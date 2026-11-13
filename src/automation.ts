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
 * Time-driven automation and background auto-pause trigger management.
 */

import {pauseDeal} from './gam_service';
import {
  DELIVERED_COLUMN_INDEX,
  ESTIMATED_QUANTITY_COLUMN_INDEX,
  FIRST_DATA_ROW_INDEX,
  getConfiguredThreshold,
  HEADER_ROW_INDEX,
  HEADERS,
  LINE_ITEM_ID_COLUMN_INDEX,
  parseNumericCellValue,
  PAUSED_STATUS_KEYWORD,
  PROGRESS_COLUMN_INDEX,
  retrievePDLineItems,
  safeAlert,
  SHEET_NAME,
  STATUS_COLUMN_INDEX,
} from './ui';

const TRIGGER_FUNCTION_NAME = 'autoPauseHighDeliveryDeals';

/** Removes any existing time-driven triggers for the auto-pause handler. */
function deleteExistingHourlyTriggers(): boolean {
  let removed = false;
  for (const trigger of ScriptApp.getProjectTriggers()) {
    if (trigger.getHandlerFunction() === TRIGGER_FUNCTION_NAME) {
      ScriptApp.deleteTrigger(trigger);
      removed = true;
    }
  }
  return removed;
}

/** Scans active deals in the sheet and pauses any deal meeting or exceeding the threshold. */
export function autoPauseHighDeliveryDeals(
  event?: GoogleAppsScript.Events.TimeDriven,
): void {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sheet == null) return;

  const networkCode = String(sheet.getRange('B1').getValue() ?? '').trim();
  const threshold = getConfiguredThreshold(sheet);
  if (!networkCode) {
    safeAlert('Network Code is missing in cell B1.');
    return;
  }

  if (event != null) retrievePDLineItems();

  let lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW_INDEX) {
    retrievePDLineItems();
    lastRow = sheet.getLastRow();
    if (lastRow <= HEADER_ROW_INDEX) return;
  }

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
    const dealId = String(rowValues[LINE_ITEM_ID_COLUMN_INDEX] ?? '').trim();
    const estimatedQuantity = parseNumericCellValue(
      rowValues[ESTIMATED_QUANTITY_COLUMN_INDEX],
    );
    const deliveredImpressions = parseNumericCellValue(
      rowValues[DELIVERED_COLUMN_INDEX],
    );
    const status = String(rowValues[STATUS_COLUMN_INDEX] ?? '').toUpperCase();
    const rowNumber = i + FIRST_DATA_ROW_INDEX;

    const progressPercent =
      estimatedQuantity > 0
        ? (deliveredImpressions / estimatedQuantity) * 100
        : parseNumericCellValue(rowValues[PROGRESS_COLUMN_INDEX]);
    if (estimatedQuantity > 0) {
      sheet
        .getRange(rowNumber, PROGRESS_COLUMN_INDEX + 1)
        .setValue(`${progressPercent.toFixed(2)}%`);
    }

    if (
      progressPercent < threshold ||
      status.includes(PAUSED_STATUS_KEYWORD) ||
      dealId === ''
    ) {
      continue;
    }

    Logger.log(
      `Auto-Pausing deal ID: ${dealId} | Delivery: ${deliveredImpressions}/${estimatedQuantity} (${progressPercent.toFixed(1)}%) >= Threshold: ${threshold}%`,
    );

    const pauseResult = pauseDeal({
      dealId,
      networkCode,
      reason: `Auto-Paused: Delivery reached ${progressPercent.toFixed(1)}% (Threshold: ${threshold}%)`,
    });
    if (pauseResult.success) {
      pausedCount++;
      sheet
        .getRange(rowNumber, STATUS_COLUMN_INDEX + 1)
        .setValue('PAUSED (Auto)');
      sheet.getRange(rowNumber, 1, 1, HEADERS.length).setBackground('#e6e6e6');
    }
  }

  safeAlert(
    pausedCount > 0
      ? `Auto-Pause completed!\nSuccessfully paused ${pausedCount} Preferred Deal(s) that reached or exceeded the ${threshold}% threshold.`
      : `Auto-Pause scan completed. No unpaused deals exceeded the ${threshold}% threshold.`,
  );
}

/**
 * Prompts the user for confirmation and, if confirmed, replaces any existing
 * auto-pause schedule with a new hourly time-driven trigger.
 */
export function createHourlyTrigger(): void {
  try {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      'Enable Hourly Auto-Pause?',
      'Enabling this option schedules an hourly background job ' +
        '(autoPauseHighDeliveryDeals) under your account that automatically ' +
        'pauses active Preferred Deals meeting or exceeding the threshold in ' +
        'cell E1.\n\n' +
        'Note: This relies on GAM Estimated quantity ' +
        '(estimatedMinimumImpressions), which is informational only and not ' +
        'intended to control ad serving. Provided AS-IS without warranty or ' +
        'SLA.\n\n' +
        'Do you want to enable hourly auto-pause?',
      ui.ButtonSet.YES_NO,
    );
    if (response !== ui.Button.YES) {
      return;
    }
  } catch (e) {
    Logger.log('Confirmation prompt unavailable in background context:', e);
  }

  deleteExistingHourlyTriggers();
  ScriptApp.newTrigger(TRIGGER_FUNCTION_NAME)
    .timeBased()
    .everyHours(1)
    .create();
  safeAlert(
    'Hourly automation trigger created successfully!\n\n' +
      'This schedules an hourly background job (autoPauseHighDeliveryDeals) ' +
      'that automatically pauses active Preferred Deals meeting or exceeding ' +
      'the threshold in cell E1. Provided AS-IS without warranty or SLA.',
  );
}

/** Disables any active hourly triggers for this script and notifies the user. */
export function disableHourlyTrigger(): void {
  const removed = deleteExistingHourlyTriggers();
  safeAlert(
    removed
      ? 'Hourly auto-pause trigger disabled.'
      : 'No active hourly triggers found.',
  );
}
