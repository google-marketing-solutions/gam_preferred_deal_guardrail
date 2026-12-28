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
 * SOAP 1.1 XML response parsers for Google Ad Manager using Apps Script XmlService.
 */

import {GAM_NAMESPACE_URI, SOAP_ENV_URI} from './soap_builders';
import {PreferredDeal} from './types';

interface ChildTextQuery {
  readonly element: GoogleAppsScript.XML_Service.Element;
  readonly tagNames: readonly string[];
  readonly namespace: GoogleAppsScript.XML_Service.Namespace;
}

/** Parses a numeric string into a positive number, returning 0 for invalid inputs. */
function parsePositiveNumber(rawText: string | null): number {
  const trimmed = (rawText ?? '').trim();
  if (trimmed === '') return 0;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : 0;
}

/** Returns the first non-empty child text matching any of the candidate tag names. */
function getFirstChildText(query: ChildTextQuery): string | undefined {
  for (const tagName of query.tagNames) {
    const text = query.element.getChildText(tagName, query.namespace)?.trim();
    if (text != null && text !== '') return text;
  }
  return undefined;
}

/** Extracts the contracted or estimated impression goal from a GAM deal XML element. */
function extractEstimatedQuantity(
  resultElement: GoogleAppsScript.XML_Service.Element,
  gamNamespace: GoogleAppsScript.XML_Service.Namespace,
): number {
  const directMatch = getFirstChildText({
    element: resultElement,
    tagNames: [
      'estimatedMinimumImpressions',
      'contractedUnitsBought',
      'contractedQuantityForCPM',
      'units',
    ],
    namespace: gamNamespace,
  });
  const directQuantity = parsePositiveNumber(directMatch ?? null);
  if (directQuantity > 0) return directQuantity;
  const primaryGoal = resultElement.getChild('primaryGoal', gamNamespace);
  return primaryGoal != null
    ? parsePositiveNumber(primaryGoal.getChildText('units', gamNamespace))
    : 0;
}

/** Extracts the delivered impression volume from a GAM deal XML element. */
function extractDeliveredImpressions(
  resultElement: GoogleAppsScript.XML_Service.Element,
  gamNamespace: GoogleAppsScript.XML_Service.Namespace,
): number {
  const directMatch = getFirstChildText({
    element: resultElement,
    tagNames: ['impressionsDelivered', 'deliveredUnits'],
    namespace: gamNamespace,
  });
  const directImpressions = parsePositiveNumber(directMatch ?? null);
  if (directImpressions > 0) return directImpressions;
  const statsElement = resultElement.getChild('stats', gamNamespace);
  if (statsElement != null) {
    const statsImpressions = parsePositiveNumber(
      statsElement.getChildText('impressionsDelivered', gamNamespace),
    );
    if (statsImpressions > 0) return statsImpressions;
  }
  const deliveryData = resultElement.getChild('deliveryData', gamNamespace);
  return deliveryData != null
    ? parsePositiveNumber(deliveryData.getChildText('units', gamNamespace))
    : 0;
}

/** Converts a single `<results>` XML element into a PreferredDeal record. */
function parseResultElement(
  resultElement: GoogleAppsScript.XML_Service.Element,
  gamNamespace: GoogleAppsScript.XML_Service.Namespace,
): PreferredDeal | null {
  if (resultElement.getChildText('isArchived', gamNamespace) === 'true') {
    return null;
  }
  const id = resultElement.getChildText('id', gamNamespace)?.trim() ?? '';
  if (id === '') return null;
  const name = resultElement.getChildText('name', gamNamespace)?.trim() ?? '';
  const nestedDealId = resultElement
    .getChild('dealInfo', gamNamespace)
    ?.getChildText('externalDealId', gamNamespace)
    ?.trim();
  const dfpLineItemId = resultElement
    .getChildText('dfpLineItemId', gamNamespace)
    ?.trim();
  const dealId =
    (nestedDealId != null && nestedDealId !== '' ? nestedDealId : undefined) ??
    getFirstChildText({
      element: resultElement,
      tagNames: [
        'finalizedMarketplaceDealId',
        'marketplaceDealId',
        'dealId',
        'externalDealId',
        'dfpLineItemId',
      ],
      namespace: gamNamespace,
    }) ??
    id;
  const estimatedQuantity = extractEstimatedQuantity(
    resultElement,
    gamNamespace,
  );
  const deliveredImpressions = extractDeliveredImpressions(
    resultElement,
    gamNamespace,
  );
  const status =
    getFirstChildText({
      element: resultElement,
      tagNames: ['computedStatus', 'status'],
      namespace: gamNamespace,
    }) ?? 'READY';
  const progressPercent =
    estimatedQuantity > 0
      ? (deliveredImpressions / estimatedQuantity) * 100
      : 0;
  return {
    id,
    dealId,
    ...(dfpLineItemId != null && dfpLineItemId !== '' ? {dfpLineItemId} : {}),
    name,
    estimatedQuantity,
    deliveredImpressions,
    progressPercent,
    status,
  };
}

/** Parsed page of deals alongside the unfiltered XML `<results>` count for pagination. */
export interface ParsedDealsPage {
  readonly deals: PreferredDeal[];
  readonly rawResultCount: number;
}

/** Parses `<results>` elements from a GAM SOAP response operation into a ParsedDealsPage. */
function parseDealsPageFromSoapResponse(
  xmlText: string,
  responseOperationName: string,
): ParsedDealsPage {
  const deals: PreferredDeal[] = [];
  let rawResultCount = 0;
  try {
    const soapEnvNamespace = XmlService.getNamespace('soapenv', SOAP_ENV_URI);
    const gamNamespace = XmlService.getNamespace('ns1', GAM_NAMESPACE_URI);
    const results =
      XmlService.parse(xmlText)
        .getRootElement()
        ?.getChild('Body', soapEnvNamespace)
        ?.getChild(responseOperationName, gamNamespace)
        ?.getChild('rval', gamNamespace)
        ?.getChildren('results', gamNamespace) ?? [];
    rawResultCount = results.length;
    for (const resultElement of results) {
      const deal = parseResultElement(resultElement, gamNamespace);
      if (deal != null) deals.push(deal);
    }
  } catch (e) {
    Logger.log(`${responseOperationName} parse error:`, e);
  }
  return {deals, rawResultCount};
}

/** Parses a ProposalLineItemService SOAP response into PreferredDeal records. */
export function parseProposalLineItemResponse(
  xmlText: string,
): PreferredDeal[] {
  return parseDealsPageFromSoapResponse(
    xmlText,
    'getProposalLineItemsByStatementResponse',
  ).deals;
}

/** Parses a ProposalLineItemService SOAP response page with raw result count. */
export function parseProposalLineItemPage(xmlText: string): ParsedDealsPage {
  return parseDealsPageFromSoapResponse(
    xmlText,
    'getProposalLineItemsByStatementResponse',
  );
}

/** Parses a LineItemService SOAP response into PreferredDeal records. */
export function parseLineItemResponse(xmlText: string): PreferredDeal[] {
  return parseDealsPageFromSoapResponse(
    xmlText,
    'getLineItemsByStatementResponse',
  ).deals;
}

/** Parses a LineItemService SOAP response page with raw result count. */
export function parseLineItemPage(xmlText: string): ParsedDealsPage {
  return parseDealsPageFromSoapResponse(
    xmlText,
    'getLineItemsByStatementResponse',
  );
}

/** Parses the mutated entity count (`numChanges`) from a performAction SOAP response. */
export function parseNumChangesResponse(xmlText: string): number {
  try {
    const soapEnvNamespace = XmlService.getNamespace('soapenv', SOAP_ENV_URI);
    const gamNamespace = XmlService.getNamespace('ns1', GAM_NAMESPACE_URI);
    const bodyElement = XmlService.parse(xmlText)
      .getRootElement()
      ?.getChild('Body', soapEnvNamespace);
    for (const childElement of bodyElement?.getChildren() ?? []) {
      const returnValue = childElement.getChild('rval', gamNamespace);
      const numChanges = parsePositiveNumber(
        returnValue?.getChildText('numChanges', gamNamespace) ?? null,
      );
      if (numChanges > 0) return numChanges;
    }
  } catch (e) {
    Logger.log('parseNumChangesResponse error:', e);
  }
  return 0;
}
