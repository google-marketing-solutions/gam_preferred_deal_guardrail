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

import * as fs from 'fs';
import {setUpAppsScriptSimulator} from 'google3/javascript/apps/maestro/simulator/closure_apps_script_simulator-closurized';
import 'jasmine';
import * as path from 'path';
import * as vm from 'vm';

import {createHourlyTrigger, disableHourlyTrigger} from '../src/automation';
import {onEdit} from '../src/Code';
import {SHEET_NAME} from '../src/ui';

const EXPECTED_GLOBAL_ENTRY_POINTS = [
  'onOpen',
  'onEdit',
  'setupDashboardLayout',
  'retrievePDLineItems',
  'batchPauseSelected',
  'autoPauseHighDeliveryDeals',
  'createHourlyTrigger',
  'disableHourlyTrigger',
] as const;

describe('Automation Triggers & Entry Points', () => {
  beforeEach(() => {
    setUpAppsScriptSimulator();
  });

  it('replaces existing auto-pause triggers when the user confirms the Yes/No prompt', () => {
    const existingTrigger = {
      getHandlerFunction: () => 'autoPauseHighDeliveryDeals',
    } as unknown as GoogleAppsScript.Script.Trigger;
    const clockBuilderSpy =
      jasmine.createSpyObj<GoogleAppsScript.Script.ClockTriggerBuilder>(
        'ClockTriggerBuilder',
        ['everyHours', 'create'],
      );
    clockBuilderSpy.everyHours.and.returnValue(clockBuilderSpy);

    const triggerBuilderSpy =
      jasmine.createSpyObj<GoogleAppsScript.Script.TriggerBuilder>(
        'TriggerBuilder',
        ['timeBased'],
      );
    triggerBuilderSpy.timeBased.and.returnValue(clockBuilderSpy);

    const scriptAppSpy = jasmine.createSpyObj<typeof ScriptApp>('ScriptApp', [
      'getProjectTriggers',
      'deleteTrigger',
      'newTrigger',
    ]);
    scriptAppSpy.getProjectTriggers.and.returnValue([existingTrigger]);
    scriptAppSpy.newTrigger.and.returnValue(triggerBuilderSpy);
    (globalThis as unknown as Record<string, unknown>)['ScriptApp'] =
      scriptAppSpy;

    const uiSpy = {
      Button: {YES: 'YES', NO: 'NO'},
      ButtonSet: {YES_NO: 'YES_NO'},
      alert: jasmine.createSpy('alert').and.returnValue('YES'),
    };
    spyOn(SpreadsheetApp, 'getUi').and.returnValue(
      uiSpy as unknown as GoogleAppsScript.Base.Ui,
    );

    createHourlyTrigger();

    expect(uiSpy.alert).toHaveBeenCalledWith(
      'Enable Hourly Auto-Pause?',
      jasmine.stringMatching(/hourly background job/),
      'YES_NO',
    );
    expect(scriptAppSpy.deleteTrigger).toHaveBeenCalledWith(existingTrigger);
    expect(scriptAppSpy.newTrigger).toHaveBeenCalledWith(
      'autoPauseHighDeliveryDeals',
    );
    expect(clockBuilderSpy.everyHours).toHaveBeenCalledWith(1);
    expect(clockBuilderSpy.create).toHaveBeenCalled();
  });

  it('does not create or delete triggers when the user declines the Yes/No prompt', () => {
    const scriptAppSpy = jasmine.createSpyObj<typeof ScriptApp>('ScriptApp', [
      'getProjectTriggers',
      'deleteTrigger',
      'newTrigger',
    ]);
    (globalThis as unknown as Record<string, unknown>)['ScriptApp'] =
      scriptAppSpy;

    const uiSpy = {
      Button: {YES: 'YES', NO: 'NO'},
      ButtonSet: {YES_NO: 'YES_NO'},
      alert: jasmine.createSpy('alert').and.returnValue('NO'),
    };
    spyOn(SpreadsheetApp, 'getUi').and.returnValue(
      uiSpy as unknown as GoogleAppsScript.Base.Ui,
    );

    createHourlyTrigger();

    expect(uiSpy.alert).toHaveBeenCalledWith(
      'Enable Hourly Auto-Pause?',
      jasmine.stringMatching(/hourly background job/),
      'YES_NO',
    );
    expect(scriptAppSpy.deleteTrigger).not.toHaveBeenCalled();
    expect(scriptAppSpy.newTrigger).not.toHaveBeenCalled();
  });

  it('deletes matching project triggers when disabling the hourly trigger', () => {
    const matchingTrigger = {
      getHandlerFunction: () => 'autoPauseHighDeliveryDeals',
    } as unknown as GoogleAppsScript.Script.Trigger;
    const unrelatedTrigger = {
      getHandlerFunction: () => 'otherTriggerHandler',
    } as unknown as GoogleAppsScript.Script.Trigger;
    const deleteTriggerSpy = jasmine.createSpy('deleteTrigger');
    (globalThis as unknown as Record<string, unknown>)['ScriptApp'] = {
      getProjectTriggers: () => [matchingTrigger, unrelatedTrigger],
      deleteTrigger: deleteTriggerSpy,
    };

    disableHourlyTrigger();

    expect(deleteTriggerSpy).toHaveBeenCalledOnceWith(matchingTrigger);
  });

  it('updates progress percentage and background highlight when Current Delivery is edited', () => {
    const progressRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>(
        'ProgressRange',
        ['setValue'],
      );
    const rowRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>('RowRange', [
        'setBackground',
      ]);
    const sheetSpy = jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Sheet>(
      'Sheet',
      ['getName', 'getRange'],
    );
    sheetSpy.getName.and.returnValue(SHEET_NAME);
    sheetSpy.getRange.and.callFake(((
      rowOrA1: number | string,
      col?: number,
      numRows?: number,
      numCols?: number,
    ) => {
      if (rowOrA1 === 'E1') return {getValue: () => 95};
      if (numCols === 8) return rowRangeSpy;
      if (col === 4) return {getValue: () => 1000};
      if (col === 6) return progressRangeSpy;
      return {getValue: () => 'DELIVERING'};
    }) as unknown as GoogleAppsScript.Spreadsheet.Sheet['getRange']);

    const editedRangeSpy =
      jasmine.createSpyObj<GoogleAppsScript.Spreadsheet.Range>('EditedRange', [
        'getSheet',
        'getRow',
        'getColumn',
        'getValue',
      ]);
    editedRangeSpy.getSheet.and.returnValue(sheetSpy);
    editedRangeSpy.getRow.and.returnValue(4);
    editedRangeSpy.getColumn.and.returnValue(5);
    editedRangeSpy.getValue.and.returnValue(960);

    onEdit({
      range: editedRangeSpy,
    } as unknown as GoogleAppsScript.Events.SheetsOnEdit);

    expect(progressRangeSpy.setValue).toHaveBeenCalledWith('96.00%');
    expect(rowRangeSpy.setBackground).toHaveBeenCalledWith('#ffcccc');
  });

  it('declares and bridges all Apps Script V8 global entry points in the compiled bundle', () => {
    const bundlePath = path.join(
      process.env['TEST_SRCDIR'] ?? '',
      'google3/corp/gtech/ads/solutions/gam_preferred_deal_guardrail/gam_guardrail_js.js',
    );
    const compiledBundle = fs.readFileSync(bundlePath, 'utf8');
    const registeredMenuItems: Array<{label: string; callback: string}> = [];

    const menuBuilder = {
      addItem: (label: string, callback: string) => {
        registeredMenuItems.push({label, callback});
        return menuBuilder;
      },
      addSeparator: () => menuBuilder,
      addToUi: () => {},
    };
    const sandbox: Record<string, unknown> = {
      Logger: {log: () => {}},
      SpreadsheetApp: {
        getUi: () => ({
          createMenu: () => menuBuilder,
        }),
      },
    };

    vm.runInNewContext(compiledBundle, sandbox);

    for (const entryPoint of EXPECTED_GLOBAL_ENTRY_POINTS) {
      expect(compiledBundle).toMatch(
        new RegExp(`^function ${entryPoint}\\(`, 'm'),
      );
      expect(typeof sandbox[`_${entryPoint}`]).toBe('function');
      expect(typeof sandbox[entryPoint]).toBe('function');
    }

    (sandbox['onOpen'] as () => void)();

    expect(registeredMenuItems).toEqual([
      {label: '1. Setup Dashboard Layout', callback: 'setupDashboardLayout'},
      {label: '2. Retrieve PD Line Items', callback: 'retrievePDLineItems'},
      {label: '3. Pause Selected Deals', callback: 'batchPauseSelected'},
      {label: '⏱️ Enable Hourly Auto-Pause', callback: 'createHourlyTrigger'},
      {label: '🛑 Disable Hourly Auto-Pause', callback: 'disableHourlyTrigger'},
    ]);
  });
});
