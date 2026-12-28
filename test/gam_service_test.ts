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
      .createSpy<typeof XmlService.parse>('parse')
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

  it('merges ProposalLineItem estimatedQuantity with linked LineItem live delivery via dfpLineItemId', () => {
    const proposalDoc = createSoapRvalDocument(
      'getProposalLineItemsByStatementResponse',
      [
        {
          name: 'results',
          children: [
            {name: 'id', text: '3001'},
            {name: 'dfpLineItemId', text: '4001'},
            {name: 'name', text: 'Example Preferred Deal'},
            {name: 'computedStatus', text: 'DELIVERING'},
            {name: 'estimatedMinimumImpressions', text: '100000'},
            {name: 'deliveredUnits', text: '10000'},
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
            {name: 'id', text: '4001'},
            {name: 'name', text: 'Example Preferred Deal'},
            {name: 'status', text: 'DELIVERING'},
            {
              name: 'dealInfo',
              children: [{name: 'externalDealId', text: 'DEAL-4001'}],
            },
            {
              name: 'stats',
              children: [{name: 'impressionsDelivered', text: '75000'}],
            },
          ],
        },
      ],
    );

    XmlService.parse = jasmine
      .createSpy<typeof XmlService.parse>('parse')
      .and.returnValues(proposalDoc, lineItemDoc);
    spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(200, '<proposal-xml/>'),
      createHttpResponse(200, '<lineitem-xml/>'),
    );

    expect(fetchPreferredDeals('12345678', 'fake-oauth-token')).toEqual([
      {
        id: '4001',
        dealId: 'DEAL-4001',
        name: 'Example Preferred Deal',
        estimatedQuantity: 100000,
        deliveredImpressions: 75000,
        progressPercent: 75,
        status: 'DELIVERING',
      },
    ]);
  });

  it('paginates using raw result count even when a 500-item page contains archived items', () => {
    const fullPageItems = Array.from({length: 500}, (_, index) => ({
      name: 'results',
      children: [
        {name: 'id', text: String(1000 + index)},
        {name: 'name', text: `Deal ${index}`},
        {name: 'computedStatus', text: 'DELIVERING'},
        {name: 'estimatedMinimumImpressions', text: '1000'},
        ...(index === 0 ? [{name: 'isArchived', text: 'true'}] : []),
      ],
    }));
    const secondPageDoc = createSoapRvalDocument(
      'getProposalLineItemsByStatementResponse',
      [
        {
          name: 'results',
          children: [
            {name: 'id', text: '2000'},
            {name: 'name', text: 'Page 2 Deal'},
            {name: 'computedStatus', text: 'DELIVERING'},
            {name: 'estimatedMinimumImpressions', text: '2000'},
          ],
        },
      ],
    );
    const emptyLineItemsDoc = createSoapRvalDocument(
      'getLineItemsByStatementResponse',
      [],
    );

    XmlService.parse = jasmine
      .createSpy<typeof XmlService.parse>('parse')
      .and.returnValues(
        createSoapRvalDocument(
          'getProposalLineItemsByStatementResponse',
          fullPageItems,
        ),
        secondPageDoc,
        emptyLineItemsDoc,
      );
    const fetchSpy = spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(200, '<p1/>'),
      createHttpResponse(200, '<p2/>'),
      createHttpResponse(200, '<li/>'),
    );

    const deals = fetchPreferredDeals('12345678', 'fake-oauth-token');

    expect(fetchSpy).toHaveBeenCalledTimes(3);
    expect(deals.length).toBe(500);
    expect(deals[499].id).toBe('2000');
  });

  it('logs HTTP SOAP fault details when GAM returns a non-200 status', () => {
    const loggerSpy = spyOn(Logger, 'log');
    spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(500, '<soap:Fault>NETWORK_NOT_FOUND</soap:Fault>'),
      createHttpResponse(500, '<soap:Fault>NETWORK_NOT_FOUND</soap:Fault>'),
    );

    expect(fetchPreferredDeals('99999999', 'fake-oauth-token')).toEqual([]);
    expect(loggerSpy).toHaveBeenCalledWith(
      'GAM SOAP error (ProposalLineItemService, HTTP 500): <soap:Fault>NETWORK_NOT_FOUND</soap:Fault>',
    );
    expect(loggerSpy).toHaveBeenCalledWith(
      'GAM SOAP error (LineItemService, HTTP 500): <soap:Fault>NETWORK_NOT_FOUND</soap:Fault>',
    );
  });

  it('ignores duplicate LineItem entries across pages so merged metrics are preserved', () => {
    const proposalDoc = createSoapRvalDocument(
      'getProposalLineItemsByStatementResponse',
      [
        {
          name: 'results',
          children: [
            {name: 'id', text: '3001'},
            {name: 'dfpLineItemId', text: '4001'},
            {name: 'name', text: 'Example Preferred Deal'},
            {name: 'computedStatus', text: 'DELIVERING'},
            {name: 'estimatedMinimumImpressions', text: '100000'},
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
            {name: 'id', text: '4001'},
            {name: 'name', text: 'Example Preferred Deal'},
            {name: 'status', text: 'DELIVERING'},
            {
              name: 'dealInfo',
              children: [{name: 'externalDealId', text: 'DEAL-4001'}],
            },
            {
              name: 'stats',
              children: [{name: 'impressionsDelivered', text: '75000'}],
            },
          ],
        },
        {
          name: 'results',
          children: [
            {name: 'id', text: '4001'},
            {name: 'name', text: 'Example Preferred Deal'},
            {name: 'status', text: 'DELIVERING'},
            {
              name: 'dealInfo',
              children: [{name: 'externalDealId', text: 'DEAL-4001'}],
            },
            {
              name: 'stats',
              children: [{name: 'impressionsDelivered', text: '75000'}],
            },
          ],
        },
      ],
    );

    XmlService.parse = jasmine
      .createSpy<typeof XmlService.parse>('parse')
      .and.returnValues(proposalDoc, lineItemDoc);
    spyOn(UrlFetchApp, 'fetch').and.returnValues(
      createHttpResponse(200, '<proposal-xml/>'),
      createHttpResponse(200, '<lineitem-xml/>'),
    );

    expect(fetchPreferredDeals('12345678', 'fake-oauth-token')).toEqual([
      {
        id: '4001',
        dealId: 'DEAL-4001',
        name: 'Example Preferred Deal',
        estimatedQuantity: 100000,
        deliveredImpressions: 75000,
        progressPercent: 75,
        status: 'DELIVERING',
      },
    ]);
  });
});
