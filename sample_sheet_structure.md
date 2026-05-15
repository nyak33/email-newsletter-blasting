# Sample Google Sheet Structure

Create two sheets:

1. `control_panel`
2. `recipients`

## `control_panel`

| Cell | Value |
| --- | --- |
| `A1` | Started |
| `B1` | Leave blank |
| `A2` | Completed |
| `B2` | Leave blank |
| `A3` | Aborted |
| `B3` | Leave blank |
| `C1` | Triggered By |
| `D1` | Leave blank |
| `A12` | Input Sheet |
| `B12` | `recipients` |
| `C12` | `Demo Sender` |
| `D12` | `60123456789` |
| `A14` | CTA Label |
| `B14` | `Contact Us` |
| `C14` | `Newsletter Template` |
| `A16` | WhatsApp Message |
| `B16` | `Hi, I would like to learn more.` |
| `E12:E20` | Optional subject lines |

## `recipients`

| Company | Name | Email | Status | Sent At | Error Message | Email Status |
| --- | --- | --- | --- | --- | --- | --- |
| Example Foods | Ali | ali@example.com |  |  |  |  |
| Sample Studio | Sarah | sarah@example.com |  |  |  |  |
| Demo Labs | Kumar | kumar@example.com | Sent - demo1234 | 2026-01-01 10:00 |  |  |

Rows with a `Status` value starting with `Sent` are skipped during live sending.

## Gmail Draft Example

Subject:

```text
Newsletter Template
```

Body:

```html
Hi {{name}},

We are reaching out to share an update for {{company}}.

<a href="https://wa.me/{phone}?text={wa_text}">{{CtaLabel}}</a>

Best regards,
Demo Sender
```
