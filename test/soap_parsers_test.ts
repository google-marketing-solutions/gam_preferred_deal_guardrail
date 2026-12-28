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
  parseLineItemResponse,
  parseNumChangesResponse,
  parseProposalLineItemResponse,
} from '../src/soap_parsers';

/** Specification for constructing a fake Apps Script XmlService.Element in tests. */
export interface FakeElementSpec {
  readonly name: string;
  readonly text?: string;
  readonly children?: readonly FakeElementSpec[];
}

/** Creates a fake Apps Script XmlService.Element from a declarative specification. */
export function createFakeXmlElement(
  spec: FakeElementSpec,
): GoogleAppsScript.XML_Service.Element {
  const childElements = (spec.children ?? []).map(createFakeXmlElement);
  return {
    getName: () => spec.name,
    getText: () => spec.text ?? '',
    getChild: (childName: string) =>
      childElements.find((child) => child.getName() === childName) ?? null,
    getChildren: (childName?: string) =>
      childName != null
        ? childElements.filter((child) => child.getName() === childName)
        : childElements,
    getChildText: (childName: string) =>
      childElements.find((child) => child.getName() === childName)?.getText() ??
      null,
  } as unknown as GoogleAppsScript.XML_Service.Element;
}

/** Creates a fake SOAP Document wrapping an operation response and `<rval>` children. */
export function createSoapRvalDocument(
  operationName: string,
  rvalChildren: readonly FakeElementSpec[],
): GoogleAppsScript.XML_Service.Document {
  const rootElement = createFakeXmlElement({
    name: 'Envelope',
    children: [
      {
        name: 'Body',
        children: [
          {
            name: operationName,
            children: [{name: 'rval', children: rvalChildren}],
          },
        ],
      },
    ],
  });
  return {
    getRootElement: () => rootElement,
  } as unknown as GoogleAppsScript.XML_Service.Document;
}

/** Configures globalThis.XmlService to return a fake SOAP document for the given operation. */
function stubXmlServiceRval(
  operationName: string,
  rvalChildren: readonly FakeElementSpec[],
): void {
  const xmlServiceSpy = jasmine.createSpyObj<typeof XmlService>('XmlService', [
    'getNamespace',
    'parse',
  ]);
  xmlServiceSpy.getNamespace.and.returnValue(
    {} as unknown as GoogleAppsScript.XML_Service.Namespace,
  );
  xmlServiceSpy.parse.and.returnValue(
    createSoapRvalDocument(operationName, rvalChildren),
  );
  (globalThis as unknown as Record<string, unknown>)['XmlService'] =
    xmlServiceSpy;
}

describe('SOAP Response Parsers', () => {
  it('parses ProposalLineItemService response into PreferredDeal records', () => {
    stubXmlServiceRval('getProposalLineItemsByStatementResponse', [
      {
        name: 'results',
        children: [
          {name: 'id', text: '1001'},
          {name: 'name', text: 'Proposal Deal Alpha'},
          {name: 'finalizedMarketplaceDealId', text: 'DEAL-1001'},
          {name: 'computedStatus', text: 'DELIVERING'},
          {name: 'estimatedMinimumImpressions', text: '100000'},
          {name: 'deliveryData', children: [{name: 'units', text: '95500'}]},
          {name: 'isArchived', text: 'false'},
        ],
      },
    ]);

    expect(parseProposalLineItemResponse('<soap/>')).toEqual([
      {
        id: '1001',
        dealId: 'DEAL-1001',
        name: 'Proposal Deal Alpha',
        estimatedQuantity: 100000,
        deliveredImpressions: 95500,
        progressPercent: 95.5,
        status: 'DELIVERING',
      },
    ]);
  });

  it('skips archived items when parsing ProposalLineItemService responses', () => {
    stubXmlServiceRval('getProposalLineItemsByStatementResponse', [
      {
        name: 'results',
        children: [
          {name: 'id', text: '1002'},
          {name: 'isArchived', text: 'true'},
        ],
      },
    ]);

    expect(parseProposalLineItemResponse('<soap/>')).toEqual([]);
  });

  it('parses LineItemService response including nested dealInfo.externalDealId and primaryGoal.units', () => {
    stubXmlServiceRval('getLineItemsByStatementResponse', [
      {
        name: 'results',
        children: [
          {name: 'id', text: '2002'},
          {name: 'name', text: 'Standard Deal Beta'},
          {name: 'status', text: 'DELIVERING'},
          {
            name: 'dealInfo',
            children: [{name: 'externalDealId', text: 'EXT-999'}],
          },
          {name: 'primaryGoal', children: [{name: 'units', text: '50000'}]},
          {
            name: 'stats',
            children: [{name: 'impressionsDelivered', text: '49000'}],
          },
          {name: 'isArchived', text: 'false'},
        ],
      },
    ]);

    expect(parseLineItemResponse('<soap/>')).toEqual([
      {
        id: '2002',
        dealId: 'EXT-999',
        name: 'Standard Deal Beta',
        estimatedQuantity: 50000,
        deliveredImpressions: 49000,
        progressPercent: 98,
        status: 'DELIVERING',
      },
    ]);
  });

  it('extracts dfpLineItemId from ProposalLineItemService responses when present', () => {
    stubXmlServiceRval('getProposalLineItemsByStatementResponse', [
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
    ]);

    expect(parseProposalLineItemResponse('<soap/>')).toEqual([
      {
        id: '3001',
        dealId: '4001',
        dfpLineItemId: '4001',
        name: 'Example Preferred Deal',
        estimatedQuantity: 100000,
        deliveredImpressions: 10000,
        progressPercent: 10,
        status: 'DELIVERING',
      },
    ]);
  });

  it('extracts numChanges count from a performAction SOAP response', () => {
    stubXmlServiceRval('performProposalLineItemActionResponse', [
      {name: 'numChanges', text: '2'},
    ]);

    expect(parseNumChangesResponse('<soap/>')).toBe(2);
  });
});
