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
 * Core data models and interfaces for the GAM Preferred Deal Guardrail.
 */

/**
 * Represents a parsed Google Ad Manager Preferred Deal or Proposal Line Item
 * with its delivery progress metrics.
 */
export interface PreferredDeal {
  /** Internal GAM LineItem or ProposalLineItem ID. */
  readonly id: string;
  /** External Marketplace or proposal deal identifier. */
  readonly dealId: string;
  /** Linked GAM ad-server LineItem ID when parsed from a ProposalLineItem. */
  readonly dfpLineItemId?: string;
  readonly name: string;
  readonly estimatedQuantity: number;
  readonly deliveredImpressions: number;
  readonly progressPercent: number;
  readonly status: string;
}

/**
 * Outcome of a SOAP pause mutation against a Google Ad Manager deal.
 */
export interface PauseResult {
  /** Internal GAM LineItem or ProposalLineItem ID that was targeted. */
  readonly id: string;
  readonly success: boolean;
  readonly service: 'ProposalLineItemService' | 'LineItemService' | 'None';
  readonly numChanges: number;
}

/**
 * Options for pausing a Preferred Deal in Google Ad Manager.
 */
export interface PauseDealOptions {
  readonly dealId: string;
  readonly networkCode: string;
  readonly reason?: string;
  readonly oauthToken?: string;
}
