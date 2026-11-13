# Google Ad Manager (GAM) Preferred Deal Overdelivery Guardrail & Monitor

> **⚠️ IMPORTANT PRODUCT & API DISCLAIMER**: This solution uses Google Ad
> Manager's informational **Estimated quantity** (`estimatedMinimumImpressions`
> / `primaryGoal.units`) field as a threshold trigger to pause Preferred Deal
> line items. In Google Ad Manager, this field is strictly informational, is
> **not intended to be used to control or cap ad serving**, and **using it in
> this manner is unsupported and could break or change at any time** without
> notice. Furthermore, this is not an officially supported Google product and is
> provided on an "AS-IS" basis without warranties, guarantees, or Service Level
> Agreements (SLAs) of any kind.

An automated Google Sheets and Google Apps Script solution that monitors
programmatic Preferred Deals (PDs) in Google Ad Manager (GAM), flags deals
nearing or exceeding delivery thresholds, and enables automated or 1-click batch
pausing to protect publishers against overdelivery revenue loss.

## Table of Contents

-   [Overview](#overview)
-   [Key Features](#key-features)
-   [Architecture Workflow](#architecture-workflow)
-   [Prerequisites](#prerequisites)
-   [Setup Installation](#setup-installation)
-   [User Guide](#user-guide)
-   [Technical Architecture](#technical-architecture)
-   [Troubleshooting FAQ](#troubleshooting-faq)
-   [License & Disclaimer](#license-disclaimer)

## Overview

In Google Ad Manager (GAM), programmatic Preferred Deals (PDs) do not strictly
enforce hard impression caps out of the box because programmatic buyers can
continue bidding and winning impressions even after estimated volume targets are
met.

The **GAM Preferred Deal Overdelivery Guardrail** connects directly to the
Google Ad Manager SOAP API (`v202608`) to:

1.  Fetch all active and delivering Preferred Deals across
    `ProposalLineItemService` and `LineItemService`.
2.  Compare real-time delivery (`stats.impressionsDelivered` / `deliveredUnits`)
    against the informational **Estimated quantity** field
    (`estimatedMinimumImpressions` / `primaryGoal.units`), which GAM does not
    use for ad serving.
3.  Automatically highlight high-delivery deals in pink (`#ffcccc`) based on a
    user-defined threshold in cell `E1`.
4.  Provide 1-click batch pausing of selected line items and an optional
    automated hourly trigger.

## Key Features

-   **Direct API Integration**: Communicates with GAM API `v202608` using
    OAuth2, `UrlFetchApp`, and `XmlService`.
-   **Dual-Service Retrieval**: Queries both `ProposalLineItemService` and
    `LineItemService` for comprehensive Preferred Deal coverage.
-   **Configurable Threshold**: Change the alert/pause threshold in cell `E1`
    (default: 95%) with real-time row highlight updates.
-   **Batch & Automated Pausing**: Pause checked deals in 1 click or enable an
    hourly time-driven trigger.

## Architecture Workflow

```mermaid
flowchart TD
    A["Google Sheet Dashboard"] --> B["Google Apps Script Core"]
    B --> C["Google Ad Manager API v202608"]
    C --> D["ProposalLineItemService"]
    C --> E["LineItemService"]
    D --> F["Aggregate & Normalize Deal Metrics"]
    E --> F
    F --> G{"Exceeds Threshold E1?"}
    G -->|Yes| H["Highlight Pink #ffcccc / Auto-Pause"]
    G -->|No| I["Standard Row Display"]
```

## Prerequisites

1.  **Google Ad Manager 360 Account** with API access enabled (**Admin** >
    **Global settings** > **Network settings** > **API access** checked).
2.  **GAM User Account** with permissions to view and edit orders, line items,
    and programmatic proposals.
3.  **Google Sheets / Apps Script Access**.

## Setup Installation

1.  Open the
    [PD Delivery Monitor](https://docs.google.com/spreadsheets/d/1IS9CTgrKdkXFkRJqYCZiHV9A5JlLFFC3y6JhRBOq9NY/copy)
    template copy link and click **Make a copy** to create your own copy in
    Google Drive (the attached Google Apps Script is automatically included in
    your copy).
2.  Refresh the newly copied spreadsheet. You will see the **🎯 GAM Preferred
    Deals** menu appear in the toolbar.
3.  Click **🎯 GAM Preferred Deals** > **1. Setup Dashboard Layout** to configure
    your Network Code and Alert Threshold.

## User Guide

1.  **Setup Layout**: Click **🎯 GAM Preferred Deals** > **1. Setup Dashboard
    Layout**, enter your **GAM Network Code** in `B1`, and set your threshold in
    `E1` (e.g., `95%`).
2.  **Retrieve Deals**: Click **2. Retrieve PD Line Items**. Deals meeting or
    exceeding `E1` highlight in **Pink** (`#ffcccc`).
3.  **Batch Pause**: Check the box in Column H for any deals to pause and click
    **3. Pause Selected Deals**.
4.  **Hourly Guardrail**: Click **⏱️ Enable Hourly Auto-Pause** to schedule an
    hourly background cron job (`autoPauseHighDeliveryDeals`) that automatically
    re-syncs metrics and pauses active deals meeting or exceeding `E1` every
    hour, or click **🛑 Disable Hourly Auto-Pause** to remove the background
    trigger at any time.

## Technical Architecture

-   **Protocol**: SOAP 1.1 / XML over HTTPS using `UrlFetchApp` and
    `XmlService`.
-   **Authentication**: `ScriptApp.getOAuthToken()` with OAuth scope
    `https://www.googleapis.com/auth/dfp`.
-   **Services Queried**: `ProposalLineItemService`
    (`getProposalLineItemsByStatement`, `performProposalLineItemAction`) and
    `LineItemService` (`getLineItemsByStatement`, `performLineItemAction`).

## Troubleshooting FAQ

-   **Authorization error**: Ensure your Google Account has access to the target
    GAM network and API access is enabled under **Admin** > **Global
    settings** > **Network settings**.
-   **Estimated quantity is 0**: Open-delivery Preferred Deals without an
    explicit `estimatedMinimumImpressions` cap list estimated volume as `0` and
    Progress % as `0%` to prevent false-positive auto-pauses.

## License & Disclaimer

Copyright 2026 Google LLC. Licensed under the Apache License, Version 2.0. See
[`LICENSE`](LICENSE) for full terms.

Eligibility for the
[Google Open Source Software Vulnerability Rewards Program](https://bughunters.google.com/open-source-security)
is determined by the
[Google Open Source Software Vulnerability Reward Program Rules](https://bughunters.google.com/about/rules/open-source/google-open-source-software-vulnerability-reward-program-rules).

**Disclaimer**: This is not an officially supported Google product. It is
provided on an "AS-IS" basis without warranties, guarantees, or Service Level
Agreements (SLAs) of any kind. Users are solely responsible for verifying
configuration settings (`GAM Network Code` in `B1` and
`Alert / Auto-Pause Threshold` in `E1`) and monitoring any automated background
triggers enabled in their Google Ad Manager environment, as well as any
associated API quota usage.
