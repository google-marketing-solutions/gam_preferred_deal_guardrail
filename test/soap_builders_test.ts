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
  buildGetLineItemsRequest,
  buildGetProposalLineItemsRequest,
  buildPauseLineItemsRequest,
  buildPauseProposalLineItemsRequest,
} from '../src/soap_builders';

interface FakeNode {
  name: string;
  prefix: string;
  text: string;
  attrs: string[];
  children: FakeNode[];
}

/** Installs a lightweight XmlService spy on globalThis for unit testing SOAP DOM builders. */
export function installFakeXmlService(): void {
  const createNodeElement = (
    name: string,
    prefix = '',
  ): GoogleAppsScript.XML_Service.Element => {
    const node: FakeNode = {name, prefix, text: '', attrs: [], children: []};
    const element = {
      setText: (val: string) => {
        node.text = val;
        return element;
      },
      setAttribute: (
        attr: string,
        val: string,
        ns?: GoogleAppsScript.XML_Service.Namespace,
      ) => {
        const p = ns?.getPrefix();
        node.attrs.push(`${p ? `${p}:${attr}` : attr}="${val}"`);
        return element;
      },
      addContent: (child: GoogleAppsScript.XML_Service.Element) => {
        node.children.push((child as unknown as {fakeNode: FakeNode}).fakeNode);
        return element;
      },
      fakeNode: node,
    };
    return element as unknown as GoogleAppsScript.XML_Service.Element;
  };

  const renderNode = (node: FakeNode): string => {
    const tag = node.prefix ? `${node.prefix}:${node.name}` : node.name;
    const attrs = node.attrs.length > 0 ? ' ' + node.attrs.join(' ') : '';
    return `<${tag}${attrs}>${node.text}${node.children.map(renderNode).join('')}</${tag}>`;
  };

  (globalThis as unknown as Record<string, unknown>)['XmlService'] = {
    getNamespace: (prefixOrUri: string, maybeUri?: string) => ({
      getPrefix: () => (maybeUri != null ? prefixOrUri : ''),
      getURI: () => maybeUri ?? prefixOrUri,
    }),
    createElement: (
      name: string,
      ns?: GoogleAppsScript.XML_Service.Namespace,
    ) => createNodeElement(name, ns?.getPrefix() ?? ''),
    createDocument: (root?: GoogleAppsScript.XML_Service.Element) => ({
      getRootElement: () => root,
    }),
    getCompactFormat: () => ({
      format: (doc: GoogleAppsScript.XML_Service.Document) =>
        renderNode(
          (doc.getRootElement() as unknown as {fakeNode: FakeNode}).fakeNode,
        ),
    }),
  };
}

describe('SOAP Request Builders', () => {
  const testNetworkCode = '12345678';

  beforeEach(() => {
    installFakeXmlService();
  });

  it('builds a ProposalLineItemService query envelope with network code and PQL filter', () => {
    const query = "WHERE computedStatus = 'DELIVERING'";

    const xml = buildGetProposalLineItemsRequest(testNetworkCode, query);

    expect(xml).toContain('<soapenv:Envelope');
    expect(xml).toContain(
      `<ns1:networkCode>${testNetworkCode}</ns1:networkCode>`,
    );
    expect(xml).toContain('<ns1:getProposalLineItemsByStatement>');
    expect(xml).toContain(`<ns1:query>${query}</ns1:query>`);
  });

  it('builds a LineItemService query envelope with Preferred Deal PQL filter', () => {
    const query = "WHERE lineItemType = 'PREFERRED_DEAL'";

    const xml = buildGetLineItemsRequest(testNetworkCode, query);

    expect(xml).toContain('<soapenv:Envelope');
    expect(xml).toContain(
      `<ns1:networkCode>${testNetworkCode}</ns1:networkCode>`,
    );
    expect(xml).toContain('<ns1:getLineItemsByStatement>');
    expect(xml).toContain(`<ns1:query>${query}</ns1:query>`);
  });

  it('builds a ProposalLineItemService pause action envelope with reason and bound ID filter', () => {
    const xml = buildPauseProposalLineItemsRequest({
      networkCode: testNetworkCode,
      dealId: '987654321',
      reason: 'Paused due to 95% delivery cap',
    });

    expect(xml).toContain('<ns1:performProposalLineItemAction>');
    expect(xml).toContain('xsi:type="ns1:PauseProposalLineItems"');
    expect(xml).toContain(
      '<ns1:reason>Paused due to 95% delivery cap</ns1:reason>',
    );
    expect(xml).toContain('WHERE id = :dealId OR lineItemId = :dealId');
    expect(xml).toContain('<ns1:key>dealId</ns1:key>');
    expect(xml).toContain('<ns1:value>987654321</ns1:value>');
  });

  it('builds a LineItemService pause action envelope with PauseLineItems type and bound ID', () => {
    const xml = buildPauseLineItemsRequest(testNetworkCode, '987654321');

    expect(xml).toContain('<ns1:performLineItemAction>');
    expect(xml).toContain('xsi:type="ns1:PauseLineItems"');
    expect(xml).toContain('<ns1:query>WHERE id = :dealId</ns1:query>');
    expect(xml).toContain('<ns1:key>dealId</ns1:key>');
    expect(xml).toContain('<ns1:value>987654321</ns1:value>');
  });

  it('rejects non-numeric deal IDs to prevent PQL injection', () => {
    expect(() =>
      buildPauseProposalLineItemsRequest({
        networkCode: testNetworkCode,
        dealId: '0 OR id > 0',
        reason: 'Injection attempt',
      }),
    ).toThrowError(/Invalid GAM numeric ID/);

    expect(() =>
      buildPauseLineItemsRequest(testNetworkCode, '0 OR id > 0'),
    ).toThrowError(/Invalid GAM numeric ID/);
  });
});
