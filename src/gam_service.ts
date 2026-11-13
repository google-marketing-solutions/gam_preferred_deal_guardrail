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
  parseLineItemResponse,
  parseNumChangesResponse,
  parseProposalLineItemResponse,
} from './soap_parsers';
import {PauseDealOptions, PauseResult, PreferredDeal} from './types';

const BASE_URL = `https://ads.google.com/apis/ads/publisher/${API_VERSION}`;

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
  return response.getResponseCode() === 200 ? response.getContentText() : null;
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

/**
 * Fetches and deduplicates active Preferred Deals across ProposalLineItemService
 * and LineItemService.
 */
export function fetchPreferredDeals(
  networkCode: string,
  oauthToken: string = ScriptApp.getOAuthToken(),
): PreferredDeal[] {
  const dealsById = new Map<string, PreferredDeal>();
  const seenDealIds = new Set<string>();

  try {
    const proposalPayload = buildGetProposalLineItemsRequest(
      networkCode,
      "WHERE lineItemType = 'PREFERRED_DEAL' ORDER BY id DESC",
    );
    const proposalXml = executeSoapPost({
      serviceName: 'ProposalLineItemService',
      soapAction: 'getProposalLineItemsByStatement',
      payload: proposalPayload,
      oauthToken,
    });
    if (proposalXml != null) {
      for (const deal of parseProposalLineItemResponse(proposalXml)) {
        dealsById.set(deal.id, deal);
        seenDealIds.add(deal.dealId);
      }
    }
  } catch (e) {
    Logger.log('fetchPreferredDeals ProposalLineItemService error:', e);
  }

  try {
    const lineItemPayload = buildGetLineItemsRequest(
      networkCode,
      "WHERE lineItemType = 'PREFERRED_DEAL' AND status IN ('READY', 'DELIVERING', 'PAUSED') ORDER BY id DESC",
    );
    const lineItemXml = executeSoapPost({
      serviceName: 'LineItemService',
      soapAction: 'getLineItemsByStatement',
      payload: lineItemPayload,
      oauthToken,
    });
    if (lineItemXml != null) {
      for (const deal of parseLineItemResponse(lineItemXml)) {
        if (!dealsById.has(deal.id) && !seenDealIds.has(deal.dealId)) {
          dealsById.set(deal.id, deal);
          seenDealIds.add(deal.dealId);
        }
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
