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

import 'jasmine';

import {
  getConfiguredThreshold,
  getRowBackgroundColor,
  parseNumericCellValue,
  reevaluateAllRowHighlights,
} from '../src/ui';

function createSheetWithE1Value(
  cellValue: unknown,
): GoogleAppsScript.Spreadsheet.Sheet {
  const rangeSpy = jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>(
    'Range',
    ['getValue'],
  );
  rangeSpy.getValue.and.returnValue(cellValue);
  const sheetSpy = jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Sheet>(
    'Sheet',
    ['getRange'],
  );
  sheetSpy.getRange.and.returnValue(rangeSpy);
  return sheetSpy;
}

describe('Sheets Dashboard UI Utilities', () => {
  it('parses numbers and percentage strings into finite numbers', () => {
    expect(parseNumericCellValue(95)).toBe(95);
    expect(parseNumericCellValue('97.5%')).toBe(97.5);
    expect(parseNumericCellValue('')).toBe(0);
    expect(parseNumericCellValue(null)).toBe(0);
  });

  it('returns grey for paused deals, pink for overdelivering deals, and white otherwise', () => {
    expect(getRowBackgroundColor(99, 95, 'PAUSED')).toBe('#e6e6e6');
    expect(getRowBackgroundColor(95.5, 95, 'DELIVERING')).toBe('#ffcccc');
    expect(getRowBackgroundColor(80, 95, 'DELIVERING')).toBe('#ffffff');
  });

  it('reads and normalizes cell E1 thresholds across empty, decimal, and percentage inputs', () => {
    expect(getConfiguredThreshold(createSheetWithE1Value(''))).toBe(95);
    expect(getConfiguredThreshold(createSheetWithE1Value(0.92))).toBe(92);
    expect(getConfiguredThreshold(createSheetWithE1Value('98.5%'))).toBe(98.5);
  });

  it('highlights overdelivering active rows pink and paused rows grey', () => {
    const thresholdRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>(
        'ThresholdRange',
        ['getValue'],
      );
    thresholdRangeSpy.getValue.and.returnValue(95);

    const dataRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>('DataRange', [
        'getValues',
      ]);
    dataRangeSpy.getValues.and.returnValue([
      ['101', 'D-1', 'Over', 1000, 960, '96.00%', 'DELIVERING', false],
      ['102', 'D-2', 'Paused', 1000, 990, '99.00%', 'PAUSED', false],
      ['103', 'D-3', 'Healthy', 1000, 500, '50.00%', 'DELIVERING', false],
    ]);

    const rowRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>('RowRange', [
        'setBackground',
      ]);

    const sheetSpy = jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Sheet>(
      'Sheet',
      ['getLastRow', 'getRange'],
    );
    sheetSpy.getLastRow.and.returnValue(6);
    sheetSpy.getRange.and.callFake(((rowOrA1: number | string) => {
      if (rowOrA1 === 'E1') {
        return thresholdRangeSpy;
      }
      if (rowOrA1 === 4 && sheetSpy.getRange.calls.count() === 2) {
        return dataRangeSpy;
      }
      return rowRangeSpy;
    }) as unknown as GoogleAppsScript.Spreadsheet.Sheet['getRange']);

    reevaluateAllRowHighlights(sheetSpy);

    expect(rowRangeSpy.setBackground.calls.allArgs()).toEqual([
      ['#ffcccc'],
      ['#e6e6e6'],
      ['#ffffff'],
    ]);
  });
});
