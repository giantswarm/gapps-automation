# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).



## [Unreleased]

## Added

- Fall back to `out` time-off type if calendar event type is `outOfOffice` https://github.com/giantswarm/giantswarm/issues/26484 
- ai-cost: ChatGPT Business invoices update the `chatgpt` seat rows like the Claude Team invoices (#436).
- ai-cost: temporary `importChatgptInvoiceLinks()` to import ChatGPT Business invoices by their Stripe links (script property `AiCost.invoiceImportLinks`).

## Fixed

- ai-cost: invoices are recorded whatever their date of issue, so invoices forwarded weeks later are no longer skipped.
- ai-cost: ChatGPT Business invoices are downloaded from the Stripe invoice page linked in OpenAI's mails, which carry no PDF attachment.
- ai-cost: Claude Team invoices sent through Stripe (Anthropic Ireland, Limited since December 2026) are no longer skipped.

## [0.1.1] - 2023-04-26

## [0.1.0] - 2023-04-20

## [0.1.3] - 2023-04-20

## [0.1.3] - 2023-04-20

## [0.1.2] - 2023-04-20

## [0.1.1] - 2023-04-20

## [0.1.0] - 2023-04-19

## Added

- Changelog
- Build and test using GitHub Actions

[Unreleased]: https://github.com/giantswarm/gapps-automation/compare/v0.1.1...HEAD
[0.1.1]: https://github.com/giantswarm/gapps-automation/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/giantswarm/gapps-automation/compare/v0.1.3...v0.1.0
[0.1.3]: https://github.com/giantswarm/gapps-automation/compare/v0.1.3...v0.1.3
[0.1.3]: https://github.com/giantswarm/gapps-automation/compare/v0.1.2...v0.1.3
[0.1.2]: https://github.com/giantswarm/gapps-automation/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/giantswarm/gapps-automation/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/giantswarm/gapps-automation/releases/tag/v0.1.0
