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

import {setUpAppsScriptSimulator} from 'google3/javascript/apps/maestro/simulator/closure_apps_script_simulator-closurized';
import 'jasmine';

import {fetchPreferredDeals, pauseDeal} from '../src/gam_service';
import {installFakeXmlService} from './soap_builders_test';
import {createSoapRvalDocument} from './soap_parsers_test';

function createHttpResponse(
  statusCode: number,
  content: string,
): GoogleAppsScript.URL_Fetch.HTTPResponse {
  return {
    getResponseCode: () => statusCode,
    getContentText: () => content,
  } as unknown as GoogleAppsScript.URL_Fetch.HTTPResponse;
}

describe('GAM Service Client', () => {
  beforeEach(() => {
    setUpAppsScriptSimulator();
    installFakeXmlService();
  });

  it('aggregates and deduplicates active deals from ProposalLineItemService and LineItemService', () => {
    const proposalDoc = createSoapRvalDocument(
      'getProposalLineItemsByStatementResponse',
      [
        {
          name: 'results',
          children: [
            {name: 'id', text: '101'},
            {name: 'dealId', text: 'DEAL-101'},
            {name: 'name', text: 'Deal 101'},
            {name: 'computedStatus', text: 'DELIVERING'},
            {name: 'units', text: '1000'},
            {name: 'deliveredUnits', text: '960'},
          ],
        },
      ],
    );
    const lineItemDoc = createSoapRvalDocument(
      'getLineItemsByStatementResponse',
      [
        {
          name: 'results',
          children: [
            {name: 'id', text: '999'},
            {name: 'dealId', text: 'DEAL-101'},
            {name: 'name', text: 'Duplicate Deal 101'},
            {name: 'status', text: 'DELIVERING'},
          ],
        },
        {
          name: 'results',
          children: [
            {name: 'id', text: '202'},
            {name: 'name', text: 'Deal 202'},
            {name: 'status', text: 'READY'},
            {name: 'units', text: '500'},
            {name: 'impressionsDelivered', text: '100'},
          ],
        },
      ],
    );

    XmlService.parse = jasmine
      .createSpy('parse')
      .and.returnValues(proposalDoc, lineItemDoc);
    spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(200, '<proposal-xml/>'),
      createHttpResponse(200, '<lineitem-xml/>'),
    );

    expect(fetchPreferredDeals('12345678', 'fake-oauth-token')).toEqual([
      {
        id: '101',
        dealId: 'DEAL-101',
        name: 'Deal 101',
        estimatedQuantity: 1000,
        deliveredImpressions: 960,
        progressPercent: 96,
        status: 'DELIVERING',
      },
      {
        id: '202',
        dealId: '202',
        name: 'Deal 202',
        estimatedQuantity: 500,
        deliveredImpressions: 100,
        progressPercent: 20,
        status: 'READY',
      },
    ]);
  });

  it('pauses a deal via ProposalLineItemService when numChanges is positive', () => {
    XmlService.parse = jasmine
      .createSpy('parse')
      .and.returnValue(
        createSoapRvalDocument('performProposalLineItemActionResponse', [
          {name: 'numChanges', text: '1'},
        ]),
      );
    const fetchSpy = spyOn(UrlFetchApp, 'fetch').and.returnValue(
      createHttpResponse(200, '<pause-response/>'),
    );

    const result = pauseDeal({
      dealId: '101',
      networkCode: '12345678',
      reason: 'Reached cap',
      oauthToken: 'fake-token',
    });

    expect(fetchSpy).toHaveBeenCalledTimes(1);
    expect(result).toEqual({
      id: '101',
      success: true,
      service: 'ProposalLineItemService',
      numChanges: 1,
    });
  });

  it('falls back to LineItemService when ProposalLineItemService mutates zero entities', () => {
    XmlService.parse = jasmine
      .createSpy('parse')
      .and.returnValues(
        createSoapRvalDocument('performProposalLineItemActionResponse', [
          {name: 'numChanges', text: '0'},
        ]),
        createSoapRvalDocument('performLineItemActionResponse', [
          {name: 'numChanges', text: '1'},
        ]),
      );
    const fetchSpy = spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(200, '<zero/>'),
      createHttpResponse(200, '<one/>'),
    );

    const result = pauseDeal({
      dealId: '202',
      networkCode: '12345678',
      oauthToken: 'fake-token',
    });

    expect(fetchSpy).toHaveBeenCalledTimes(2);
    expect(result).toEqual({
      id: '202',
      success: true,
      service: 'LineItemService',
      numChanges: 1,
    });
  });
});
