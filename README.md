# Nebras Package Bulk Price Adjuster

A Tampermonkey userscript for the Nebras eCRM (`setup.nebraspk.com`). It bulk-edits Umr Group and package data from one popup.

**Script file:** [`nebras-package-bulk-price-adjuster.user.js`](nebras-package-bulk-price-adjuster.user.js) (open it, press **Raw** or the copy button, and paste it into a new Tampermonkey script).

## Use

Press **Alt+Shift+G** on the CRM:

- on the **Umr Group list** it edits all groups (or only the groups you name),
- **inside a group** it edits only that group.

Modes in the popup:

| Mode | What it does |
|---|---|
| Room Prices | add / subtract an amount on room prices and child / infant prices |
| Ticket Costs | adult / child / infant fares (add / subtract, or tick **Exact fare**) and the **Service Provider** by PNR |
| Exact Prices | upload a CSV (`UG, UP, Market Sharing, Market Quad, Market Triple, Market Double`; packages matched by UP code), or paste a price table |
| Active | activate / deactivate groups, optionally fix Display Order in the same visit |
| Dates / Baggage | Booking End Date + Ticket Date = departure date; baggage per PNR (`4SQ3D4  20/30 KG`) |

Target groups by **PNR or group number** (`4SQ3D4`, `UG-101065`, `101065`) in any paste format; they are opened in the order you paste them. Every run downloads a log file.

Ctrl+Enter applies from anywhere in the popup, Esc closes it.

## Notes

- Test on one or two groups first. A run writes to the CRM.
- Written for one CRM installation: it reads the page's labels and DevExpress controls, so a CRM update can break a step. The log says which one.
- No warranty.
