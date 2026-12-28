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
 * GAM API service client executing SOAP queries and actions over UrlFetchApp.
 */

import {
  API_VERSION,
  buildGetLineItemsRequest,
  buildGetProposalLineItemsRequest,
  buildPauseLineItemsRequest,
  buildPauseProposalLineItemsRequest,
} from './soap_builders';
import {
  ParsedDealsPage,
  parseLineItemPage,
  parseNumChangesResponse,
  parseProposalLineItemPage,
} from './soap_parsers';
import {PauseDealOptions, PauseResult, PreferredDeal} from './types';

const BASE_URL = `https://ads.google.com/apis/ads/publisher/${API_VERSION}`;
const PAGE_SIZE = 500;
const MAX_PAGES = 20;

const ACTIVE_DEAL_STATUSES: readonly string[] = [
  'READY',
  'DELIVERING',
  'PAUSED',
  'ACTIVE',
  'DELIVERY_EXTENDED',
  'NEEDS_CREATIVES',
];

const EXCLUDED_DEAL_STATUSES = new Set([
  'COMPLETED',
  'INACTIVE',
  'DRAFT',
  'ARCHIVED',
]);

interface SoapRequestParams {
  readonly serviceName: 'ProposalLineItemService' | 'LineItemService';
  readonly soapAction: string;
  readonly payload: string;
  readonly oauthToken: string;
}

/** Executes a POST request against a GAM SOAP endpoint and returns the XML response body on HTTP 200. */
function executeSoapPost(params: SoapRequestParams): string | null {
  const response = UrlFetchApp.fetch(`${BASE_URL}/${params.serviceName}`, {
    method: 'post',
    contentType: 'text/xml',
    headers: {
      'Authorization': `Bearer ${params.oauthToken}`,
      'SOAPAction': params.soapAction,
    },
    payload: params.payload,
    muteHttpExceptions: true,
  });
  const statusCode = response.getResponseCode();
  const body = response.getContentText();
  if (statusCode === 200) {
    return body;
  }
  Logger.log(
    `GAM SOAP error (${params.serviceName}, HTTP ${statusCode}): ${body}`,
  );
  return null;
}

/** Returns whether a deal status represents an active or paused deal to display. */
function isTrackableDealStatus(status: string): boolean {
  const normalizedStatus = status.toUpperCase();
  if (EXCLUDED_DEAL_STATUSES.has(normalizedStatus)) {
    return false;
  }
  return ACTIVE_DEAL_STATUSES.some((activeStatus) =>
    normalizedStatus.includes(activeStatus),
  );
}

/** Fetches all pages of deals for a GAM statement query using LIMIT/OFFSET pagination. */
function fetchPagedDeals(
  buildPayload: (query: string) => string,
  serviceName: 'ProposalLineItemService' | 'LineItemService',
  soapAction: string,
  baseQuery: string,
  parsePage: (xml: string) => ParsedDealsPage,
  oauthToken: string,
): PreferredDeal[] {
  const allDeals: PreferredDeal[] = [];
  let offset = 0;

  for (let pageIndex = 0; pageIndex < MAX_PAGES; pageIndex++) {
    const pagedQuery = `${baseQuery} LIMIT ${PAGE_SIZE} OFFSET ${offset}`;
    const xml = executeSoapPost({
      serviceName,
      soapAction,
      payload: buildPayload(pagedQuery),
      oauthToken,
    });
    if (xml == null) break;

    const page = parsePage(xml);
    allDeals.push(...page.deals);
    if (page.rawResultCount < PAGE_SIZE) break;
    if (pageIndex === MAX_PAGES - 1) {
      Logger.log(
        `Reached MAX_PAGES (${MAX_PAGES}) pagination limit for ${serviceName}.`,
      );
      break;
    }
    offset += PAGE_SIZE;
  }

  return allDeals;
}

/** Merges a ProposalLineItem record with its linked trafficked LineItem record. */
function mergeProposalAndLineItem(
  proposalDeal: PreferredDeal,
  lineItemDeal: PreferredDeal,
): PreferredDeal {
  const preferLineItemIdentity =
    proposalDeal.dfpLineItemId === lineItemDeal.id ||
    lineItemDeal.deliveredImpressions > 0;
  const estimatedQuantity =
    lineItemDeal.estimatedQuantity > 0
      ? lineItemDeal.estimatedQuantity
      : proposalDeal.estimatedQuantity;
  const deliveredImpressions =
    lineItemDeal.deliveredImpressions > 0
      ? lineItemDeal.deliveredImpressions
      : proposalDeal.deliveredImpressions;
  const dealId =
    lineItemDeal.dealId !== lineItemDeal.id
      ? lineItemDeal.dealId
      : proposalDeal.dealId;
  const progressPercent =
    estimatedQuantity > 0
      ? (deliveredImpressions / estimatedQuantity) * 100
      : 0;

  return {
    id: preferLineItemIdentity ? lineItemDeal.id : proposalDeal.id,
    dealId,
    name: preferLineItemIdentity
      ? lineItemDeal.name || proposalDeal.name
      : proposalDeal.name,
    estimatedQuantity,
    deliveredImpressions,
    progressPercent,
    status: lineItemDeal.status || proposalDeal.status,
  };
}

/**
 * Fetches, merges, and deduplicates active Preferred Deals across
 * ProposalLineItemService and LineItemService.
 */
export function fetchPreferredDeals(
  networkCode: string,
  oauthToken: string = ScriptApp.getOAuthToken(),
): PreferredDeal[] {
  const dealsById = new Map<string, PreferredDeal>();
  const idByDealId = new Map<string, string>();
  const idByDfpLineItemId = new Map<string, string>();

  try {
    const proposalDeals = fetchPagedDeals(
      (query) => buildGetProposalLineItemsRequest(networkCode, query),
      'ProposalLineItemService',
      'getProposalLineItemsByStatement',
      "WHERE lineItemType = 'PREFERRED_DEAL' AND isArchived = false ORDER BY id DESC",
      parseProposalLineItemPage,
      oauthToken,
    );
    for (const deal of proposalDeals) {
      dealsById.set(deal.id, deal);
      if (deal.dealId && deal.dealId !== deal.dfpLineItemId) {
        idByDealId.set(deal.dealId, deal.id);
      }
      if (deal.dfpLineItemId) {
        idByDfpLineItemId.set(deal.dfpLineItemId, deal.id);
      }
    }
  } catch (e) {
    Logger.log('fetchPreferredDeals ProposalLineItemService error:', e);
  }

  try {
    const lineItemDeals = fetchPagedDeals(
      (query) => buildGetLineItemsRequest(networkCode, query),
      'LineItemService',
      'getLineItemsByStatement',
      "WHERE lineItemType = 'PREFERRED_DEAL' AND status IN ('READY', 'DELIVERING', 'PAUSED') ORDER BY id DESC",
      parseLineItemPage,
      oauthToken,
    );
    const seenLineItemIds = new Set<string>();
    for (const lineItemDeal of lineItemDeals) {
      if (seenLineItemIds.has(lineItemDeal.id)) continue;
      seenLineItemIds.add(lineItemDeal.id);

      const matchedProposalId =
        idByDfpLineItemId.get(lineItemDeal.id) ??
        idByDealId.get(lineItemDeal.dealId);
      const matchedProposal =
        (matchedProposalId != null
          ? dealsById.get(matchedProposalId)
          : undefined) ?? dealsById.get(lineItemDeal.id);

      if (matchedProposal != null) {
        const merged = mergeProposalAndLineItem(matchedProposal, lineItemDeal);
        dealsById.delete(matchedProposal.id);
        dealsById.set(merged.id, merged);
      } else {
        dealsById.set(lineItemDeal.id, lineItemDeal);
      }
    }
  } catch (e) {
    Logger.log('fetchPreferredDeals LineItemService error:', e);
  }

  return Array.from(dealsById.values()).filter((deal) =>
    isTrackableDealStatus(deal.status),
  );
}

/**
 * Pauses a Preferred Deal in GAM, attempting ProposalLineItemService first
 * and falling back to LineItemService.
 */
export function pauseDeal(options: PauseDealOptions): PauseResult {
  const {
    dealId,
    networkCode,
    reason = 'Paused by GAM Preferred Deal Guardrail',
    oauthToken = ScriptApp.getOAuthToken(),
  } = options;

  try {
    const proposalXml = executeSoapPost({
      serviceName: 'ProposalLineItemService',
      soapAction: 'performProposalLineItemAction',
      payload: buildPauseProposalLineItemsRequest({
        networkCode,
        dealId,
        reason,
      }),
      oauthToken,
    });
    if (proposalXml != null) {
      const numChanges = parseNumChangesResponse(proposalXml);
      if (numChanges > 0) {
        return {
          id: dealId,
          success: true,
          service: 'ProposalLineItemService',
          numChanges,
        };
      }
    }
  } catch (e) {
    Logger.log(`pauseDeal ProposalLineItemService error (${dealId}):`, e);
  }

  try {
    const lineItemXml = executeSoapPost({
      serviceName: 'LineItemService',
      soapAction: 'performLineItemAction',
      payload: buildPauseLineItemsRequest(networkCode, dealId),
      oauthToken,
    });
    if (lineItemXml != null) {
      const numChanges = parseNumChangesResponse(lineItemXml);
      if (numChanges > 0) {
        return {
          id: dealId,
          success: true,
          service: 'LineItemService',
          numChanges,
        };
      }
    }
  } catch (e) {
    Logger.log(`pauseDeal LineItemService error (${dealId}):`, e);
  }

  return {id: dealId, success: false, service: 'None', numChanges: 0};
}
