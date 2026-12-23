# Huawei U2020 Radio Operations Tool

A Python desktop utility (Qt) designed to automate repetitive radio site operations on **Huawei U2020**: inventory lookups, scenario-based validation script generation, and bulk replacement in Excel exports.

> **Note:** This repository contains a sanitized version of the tool no internal endpoints, credentials, or production site data.

## Features

* **Authenticated Session Handling:** Uses **Playwright** to log into U2020 and persist session cookies as JSON for reuse.
* **Inventory & Metadata Lookup:** Uses **`requests`** (with saved session cookies) and plain Python parsing of **MML** output to retrieve CoMPT, 3G, RNC, and BSC names from a site name.
* **Validation Script Generator:** Generates site validation scripts based on the selected scenario (e.g., new site, new band, TDD MIMO cells).
* **Bulk IP Replacement:** Uses **`xlwings`** (`sheet.used_range.api.Replace`) to perform fast bulk IP address (or any vlaue) replacements inside Excel files exported from U2020 while preserving native Excel formatting.

## Tech Stack

* Python 3
* Qt (desktop GUI)
* Playwright (login & cookie export)
* `requests` (HTTP data retrieval & MML parsing)
* `xlwings` (Excel automation; requires Microsoft Excel on Windows/macOS)
