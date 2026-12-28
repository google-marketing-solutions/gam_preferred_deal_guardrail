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
 * SOAP 1.1 XML request builders for Google Ad Manager using Apps Script XmlService.
 */

/** Supported Google Ad Manager SOAP API version. */
export const API_VERSION = 'v202608';

/** SOAP 1.1 Envelope XML namespace URI. */
export const SOAP_ENV_URI = 'http://schemas.xmlsoap.org/soap/envelope/';

/** Google Ad Manager Publisher API XML namespace URI. */
export const GAM_NAMESPACE_URI = `https://www.google.com/apis/ads/publisher/${API_VERSION}`;

const XSI_URI = 'http://www.w3.org/2001/XMLSchema-instance';
const APP_NAME = 'GAM_PD_Monitor_v1.0.0';

interface PauseProposalLineItemRequestOptions {
  readonly networkCode: string;
  readonly dealId: string;
  readonly reason: string;
}

/** Resolves the XML namespaces required for GAM SOAP envelopes. */
function getSoapNamespaces() {
  return {
    soapNs: XmlService.getNamespace('soapenv', SOAP_ENV_URI),
    gamNs: XmlService.getNamespace('ns1', GAM_NAMESPACE_URI),
    xsiNs: XmlService.getNamespace('xsi', XSI_URI),
  };
}

/** Wraps a GAM operation element inside a SOAP 1.1 Envelope with a RequestHeader. */
function buildSoapEnvelope(
  networkCode: string,
  opEl: GoogleAppsScript.XML_Service.Element,
): string {
  const {soapNs, gamNs} = getSoapNamespaces();
  const requestHeader = XmlService.createElement('RequestHeader', gamNs)
    .addContent(
      XmlService.createElement('networkCode', gamNs).setText(networkCode),
    )
    .addContent(
      XmlService.createElement('applicationName', gamNs).setText(APP_NAME),
    );
  const envelope = XmlService.createElement('Envelope', soapNs)
    .addContent(
      XmlService.createElement('Header', soapNs).addContent(requestHeader),
    )
    .addContent(XmlService.createElement('Body', soapNs).addContent(opEl));
  return XmlService.getCompactFormat().format(
    XmlService.createDocument(envelope),
  );
}

/** Validates that a GAM entity ID is a non-empty unsigned decimal integer. */
function validateNumericDealId(dealId: string): string {
  const normalizedId = dealId.trim();
  if (!/^\d+$/.test(normalizedId)) {
    throw new Error(`Invalid GAM numeric ID: ${dealId}`);
  }
  return normalizedId;
}

/** Builds a PQL filterStatement XML element for GAM query and action operations. */
function buildFilterStatementElement(
  query: string,
  gamNs: GoogleAppsScript.XML_Service.Namespace,
  dealIdBindValue?: {
    readonly value: string;
    readonly xsiNs: GoogleAppsScript.XML_Service.Namespace;
  },
): GoogleAppsScript.XML_Service.Element {
  const filterEl = XmlService.createElement(
    'filterStatement',
    gamNs,
  ).addContent(XmlService.createElement('query', gamNs).setText(query));
  if (dealIdBindValue != null) {
    const valueEl = XmlService.createElement('value', gamNs)
      .setAttribute('type', 'ns1:NumberValue', dealIdBindValue.xsiNs)
      .addContent(
        XmlService.createElement('value', gamNs).setText(dealIdBindValue.value),
      );
    const entryEl = XmlService.createElement('values', gamNs)
      .addContent(XmlService.createElement('key', gamNs).setText('dealId'))
      .addContent(valueEl);
    filterEl.addContent(entryEl);
  }
  return filterEl;
}

/** Builds a SOAP query envelope for the specified GAM statement operation. */
function buildStatementQueryRequest(
  networkCode: string,
  opName: string,
  query: string,
): string {
  const {gamNs} = getSoapNamespaces();
  const opEl = XmlService.createElement(opName, gamNs).addContent(
    buildFilterStatementElement(query, gamNs),
  );
  return buildSoapEnvelope(networkCode, opEl);
}

/** Builds the SOAP request payload for ProposalLineItemService.getProposalLineItemsByStatement. */
export function buildGetProposalLineItemsRequest(
  networkCode: string,
  query: string,
): string {
  return buildStatementQueryRequest(
    networkCode,
    'getProposalLineItemsByStatement',
    query,
  );
}

/** Builds the SOAP request payload for LineItemService.getLineItemsByStatement. */
export function buildGetLineItemsRequest(
  networkCode: string,
  query: string,
): string {
  return buildStatementQueryRequest(
    networkCode,
    'getLineItemsByStatement',
    query,
  );
}

/** Builds the SOAP request payload for ProposalLineItemService.performProposalLineItemAction. */
export function buildPauseProposalLineItemsRequest(
  options: PauseProposalLineItemRequestOptions,
): string {
  const validatedDealId = validateNumericDealId(options.dealId);
  const {gamNs, xsiNs} = getSoapNamespaces();
  const actionEl = XmlService.createElement('proposalLineItemAction', gamNs)
    .setAttribute('type', 'ns1:PauseProposalLineItems', xsiNs)
    .addContent(
      XmlService.createElement('reason', gamNs).setText(options.reason),
    );
  const query = 'WHERE id = :dealId OR lineItemId = :dealId';
  const opEl = XmlService.createElement('performProposalLineItemAction', gamNs)
    .addContent(actionEl)
    .addContent(
      buildFilterStatementElement(query, gamNs, {
        value: validatedDealId,
        xsiNs,
      }),
    );
  return buildSoapEnvelope(options.networkCode, opEl);
}

/** Builds the SOAP request payload for LineItemService.performLineItemAction. */
export function buildPauseLineItemsRequest(
  networkCode: string,
  dealId: string,
): string {
  const validatedDealId = validateNumericDealId(dealId);
  const {gamNs, xsiNs} = getSoapNamespaces();
  const actionEl = XmlService.createElement(
    'lineItemAction',
    gamNs,
  ).setAttribute('type', 'ns1:PauseLineItems', xsiNs);
  const opEl = XmlService.createElement('performLineItemAction', gamNs)
    .addContent(actionEl)
    .addContent(
      buildFilterStatementElement('WHERE id = :dealId', gamNs, {
        value: validatedDealId,
        xsiNs,
      }),
    );
  return buildSoapEnvelope(networkCode, opEl);
}
