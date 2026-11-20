# Changelog

## 0.1.1

- Fix conversion of message URLs containing percent-encoded folder IDs instead of named folders.
- Validate percent escapes in both folder and message IDs while preserving the original message ID encoding.
- Add regression tests and VS Code command, Quick Fix, bulk conversion, and Undo coverage for encoded-folder routes.

## 0.1.0

- Convert Outlook Web folder message URLs in Markdown using the context menu, selections, Quick Fixes, or a bulk command.
- Preserve source formatting and encoded message IDs; exclude code and unsupported URLs.
- Add settings, automated unit and VS Code integration tests, and CI packaging.
