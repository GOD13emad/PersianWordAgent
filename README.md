# PersianWordAgent

<p align="center">
  <img src="https://raw.githubusercontent.com/TandemVector-Labs/.github/main/brand/social/PersianWordAgent.png" alt="Persian Word Agent visual project card" width="720">
</p>

<p align="center">
  <img src="assets/project-cover.svg" alt="Persian Word Agent — conceptual vector project artwork, not a product screenshot" width="960">
</p>

**PersianWordAgent** is a Windows desktop assistant for controlled formatting, auditing, and repair of Persian Microsoft Word documents.

> این مخزن برای انتشار نسخه‌های اجرایی PersianWordAgent است. کد منبع برنامه در این مخزن منتشر نمی‌شود.

## Current release

**Persian WordAgent 1.0.0** — the current GitHub Latest release (tag `v1.0.0-qh01-preview`).

- Windows x64
- Microsoft Word desktop required for Word-native operations
- Binary-only distribution

### Download

[Download the official Windows package from the current release](https://github.com/GOD13emad/PersianWordAgent/releases/tag/v1.0.0-qh01-preview):

`PersianWordAgent-v1.0.0-Windows-x64.zip`

SHA-256:

`0DFF8B2FAD92DE03DB91C33BDCC8FCA6914ECF1B4B8D41694952D4ECED336906`

### Test and prerelease builds

[WordAgent 2.0.0-rc10](https://github.com/GOD13emad/PersianWordAgent/releases/tag/v2.0.0-rc10) is a test/prerelease candidate, not a final supported release. Its installer is unsigned and independent GitHub-mode installation testing remains open. Follow the release-specific verification instructions; do not disable Windows security protections.

نسخهٔ ۱٫۰٫۰ در بخش Latest گیت‌هاب قرار دارد؛ نسخهٔ ۲٫۰٫۰-rc10 آزمایشی است و جایگزین انتشار فعلی محسوب نمی‌شود.

## Capabilities

- Persian/RTL document handling
- profile-based document classification and repair
- controlled-copy workflow so the original input remains unchanged
- Word-native Table of Contents refresh
- heading, table, caption, and pagination integrity checks
- fail-closed handling for unsupported or unsafe states
- Microsoft Word rendering validation

## Safety

Keep backups of important documents. PersianWordAgent uses controlled copies and validation gates, but it should not replace normal document backup practices.

## Privacy

Do not attach confidential Word documents, credentials, access tokens, private evidence packages, or organization-internal files to public GitHub issues.

## Verification

Every official release includes `SHA256SUMS.txt`. Verify the SHA-256 checksum of the downloaded package before use.

## Distribution

PersianWordAgent is distributed as official Windows binaries through this repository's **Releases** page. Source code is not included in the public distribution.

## License

PersianWordAgent is **not open source**. Binary use is governed by the **PersianWordAgent Binary Distribution License 1.0** in `LICENSE.txt`.

Copyright © 2026 GOD13emad. All rights reserved.
