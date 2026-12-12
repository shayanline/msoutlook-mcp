# Changelog

All notable changes to this project are documented here. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project follows
[Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.7.1] - 2026-12-12

### Fixed
- Named HTML email signatures now include Outlook's signature marker so selecting the signature in Outlook on the web replaces the existing copy instead of adding a duplicate. See [issue #11](https://github.com/shayanline/msoutlook-mcp/issues/11).
- Stored signature HTML keeps its original whitespace so spaces between names and formatted line breaks are preserved.
- Bodies that already contain a named Outlook signature keep that signature without adding another copy.
- Messages without an available signature escape plain text once, preventing characters such as `&` from appearing as HTML entities.

## [0.6.0] - 2026-10-19

### Added
- Meeting responses can now include an alternative time when they are tentatively accepted or declined.
- The organizer updates the meeting after accepting the proposal.

## [0.5.0] - 2026-10-01

### Added
- Outgoing email tools now read and apply the signatures selected in Outlook. New emails and drafts use the new mail signature, while replies and forwards use the reply signature.
- Every composition tool accepts `include_signature: false` when a message should omit the selected signature.

### Changed
- Complete signature HTML is preserved, including embedded images and booking links.
- Legacy Outlook signatures are supported when roaming signatures are unavailable. Email composition continues without a signature when Outlook's internal settings endpoint cannot be reached.

## [0.4.2] - 2026-09-03

### Fixed
- Consumer Outlook login now accepts opaque OWA access tokens and uses the MSAL `expiresOn` timestamp to validate their lifetime, so personal Microsoft accounts can save an authenticated session.

## [0.4.1] - 2026-07-24

### Fixed
- Login / token extraction against MSAL Browser v4 encrypted `localStorage` cache: decrypt entries using the `msal.cache.encryption` session cookie (AES-GCM + HKDF), matching `@azure/msal-browser`. Without this, OWA tokens appear present but extraction fails with `hasOwaToken: false` / `hasRefreshToken: false`.
- Login against Outlook on the web’s unified host `outlook.cloud.microsoft` (Microsoft 365 Message Center MC950871 / cloud.microsoft domain migration): navigate to the new mail URL and read MSAL storage from that origin, while still accepting legacy `outlook.office.com` / `outlook.office365.com` sessions. REST calls remain on `outlook.office.com`.

## [0.4.0] - 2026-06-10

### Added
- Recurring events: `outlook_create_event` and `outlook_update_event` take an optional `recurrence` object (maps to Graph `patternedRecurrence`) covering daily, weekly, absolute and relative monthly and yearly patterns, intervals, and `endDate`, `numbered`, or `noEnd` ranges with a recurrence time zone.
- Event reminders: `reminder_minutes_before_start` and `is_reminder_on` on create and update (Graph supports a single reminder per event).
- Event metadata on create and update: `show_as`, `categories`, and `is_private` (sensitivity), useful when mirroring personal events into a work calendar.

### Fixed
- `outlook_list_events` now anchors the default end of the window on the given start, so a future `start_date` without an `end_date` returns a forward week instead of an empty window ending "now". Listing continues to use `calendarView`, which scopes results to the window and expands recurring series into instances.

## [0.3.1] - 2026-06-04

### Changed
- Documentation: point the `msteams-mcp` reference at `@shayanline/msteams-mcp`.

## [0.3.0] - 2026-06-04

### Added
- Review-first drafts: `outlook_create_reply_draft`, `outlook_create_forward_draft`, `outlook_update_draft`.
- Attachments: send files with `outlook_send_email`/`outlook_create_draft`, plus `outlook_add_attachment`, `outlook_list_attachments`, `outlook_save_attachment`.
- Conversation, categories and folders: `outlook_get_conversation`, `outlook_set_categories`, `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`.
- Calendar scheduling: `outlook_get_schedule`, `outlook_find_meeting_times`, `outlook_cancel_event`, `outlook_forward_event`.
- People and org directory: `outlook_get_availability`, `outlook_get_user_profile`, `outlook_get_manager`, `outlook_get_direct_reports`, `outlook_get_user_photo`.
- Out of office: `outlook_get_automatic_replies`, `outlook_set_automatic_replies`.

### Changed
- Email bodies default to HTML and plain-text newlines auto-convert to `<br>` so messages no longer collapse into one block.

## [0.1.x]

See the [GitHub releases](https://github.com/shayanline/msoutlook-mcp/releases) for earlier history.

[Unreleased]: https://github.com/shayanline/msoutlook-mcp/compare/v0.7.1...HEAD
[0.7.1]: https://github.com/shayanline/msoutlook-mcp/compare/v0.7.0...v0.7.1
[0.6.0]: https://github.com/shayanline/msoutlook-mcp/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/shayanline/msoutlook-mcp/compare/v0.4.2...v0.5.0
[0.4.2]: https://github.com/shayanline/msoutlook-mcp/compare/v0.4.1...v0.4.2
[0.4.1]: https://github.com/shayanline/msoutlook-mcp/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/shayanline/msoutlook-mcp/compare/v0.3.1...v0.4.0
[0.3.1]: https://github.com/shayanline/msoutlook-mcp/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/shayanline/msoutlook-mcp/compare/v0.1.3...v0.3.0
