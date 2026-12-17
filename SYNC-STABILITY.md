# Conditional calendar event mapping and managed attachments

## Use cases

- A work calendar includes company-wide meetings with dozens or hundreds of attendees. A secondary calendar is used mainly to see the schedule, so transporting a large attendee list is unnecessary and may slow down synchronization. Small meetings should retain their participants.
- Meeting invitations contain long instructions, formatted mail threads, pasted screenshots or other rich text. Those optional fields can dominate the size of the serialized calendar resource. A size-limited CalDAV server should still receive the subject, time, location and essential recurrence information when possible.
- A calendar event includes meeting material as a file attachment. Where the server supports RFC 8607 managed attachments, binary files should not have to be embedded into the ICS resource; failure to transfer a file should not prevent normal event synchronization.
- Several synchronization profiles may point at the same collection. Two writers, especially one using replicate/two-way mode, can cause unintended deletions or write conflicts.

## Configuration

Configure each profile under **Event Mapping Settings**. These features are opt-in or disabled by default.

- **General Event Mapping Settings:** maximum plain-text body size in KiB (truncate at a UTF-8 character boundary when necessary); maximum HTML/RTF size in KiB (omit excessive rich body).
- **Scheduling Settings:** skip organizer and attendees at an inclusive recipient-count threshold or when an Outlook event belongs to a configured category (case-insensitive); zero disables the numeric threshold.
- **Calendar size and diagnostics:** target actual UTF-8 serialized calendar size; reduce optional rich text before plain text, retaining core event data and recurrence exceptions. The target is soft if essential data alone exceeds it. If configured reduction is possible, retry a rejected HTTP 507 write once with a smaller optional payload. Mapping-performance logging is optional and does not log event content.
- **Attachment mapping:** enable managed attachments and select embedded images and/or regular files; configure maximum size per attachment, aggregate size and count. Defaults are 5 MiB, 20 MiB and 10 files when enabled; zero disables a configured numeric limit, while hard safety bounds remain.

Lossy mappings use field/ownership markers to avoid interpreting intentionally omitted content as a deletion on the other side. Recovery requires a successful complete mapping from the original side; existing unchanged events may need a new synchronization after settings change. Do not reset caches without a backup.

Attachment binary transfer is separate from event writes using RFC 8607. Managed IDs and SHA-256 hashes allow safe reconciliation; ambiguous same-name files or incomplete snapshots are retained without blind replacement/deletion. CID images in Outlook are not deleted during reverse mapping. Transient attachment failures are queued in profile metadata and retried on subsequent eligible synchronization runs, at most three deferred attempts (after 1, 5, and 15 minutes), without rewriting the event body. HTTP 429 handling is bounded and conditional on the server version. Attachment downloads use the authenticated origin; a narrow same-realm iCloud gateway exception is present.

Profile validation detects active writers to the same normalized collection URL when the combination is potentially destructive. This is a safeguard, not a guarantee against all concurrent writes.

## Implementation boundary

- Managed attachments require server support. Unsupported POST operations, unverified attachments, conflicts and transfer failures are non-blocking where possible. Attachment-only retry is conditional and does not imply guaranteed delivery.
- Per-instance recurring-event attachment upload/import and full inline-image rendering round-trip are not implemented. Ordinary managed attachment import is supported; embedded images are handled conservatively.
- A same-name attachment with different or unverified content and no reliable identity mapping is retained with a warning, rather than overwritten.
- Full integration coverage across all CalDAV servers and Outlook account configurations is still needed, particularly iCloud gateway behavior and recurrence exceptions.
- No fork-specific product-version or installer changes are part of this contribution.

## Suggested manual verification

1. Test existing profiles with default settings: ordinary event mapping should remain unchanged.
2. With a small meeting and a large meeting (e.g. threshold 50 recipients), verify that only the latter omits organizer/attendees and that core event data still arrives. Test reverse synchronization to check that intentionally omitted fields are not erased.
3. Set limits on a long Unicode body and large HTML description; check resulting ICS UTF-8 size, time/location/recurrence and source-side preservation. Remove limits and verify full mapping can recover.
4. On an RFC 8607-capable calendar, add a regular file, edit the event without changing the file, then test a verified attachment replacement/removal. Simulate a transfer failure and confirm the event survives and deferred retries do not overwrite its body. Check ambiguous same-name attachments are not overwritten.
5. Configure two active writers pointing at the same collection, including a replicate profile; verify the UI rejects potentially destructive overlap while non-destructive combinations remain allowed.
