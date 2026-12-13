# viji_amma_cash_entries

A simple page for entering India cash transactions (date, details, amount,
money in or out). It runs on GitHub Pages:
https://patchaik.github.io/viji_amma_cash_entries/

Each save adds the entry to `data/entries.json` in this repository as a new
commit, so every change has a history and can be undone.

## First-time setup on a phone or laptop
1. Open the page link above.
2. Paste the access token you were given and tap **Save**. The browser
   remembers it, so this is needed only once per device.

## Data format
`data/entries.json` is a list of entries:
`{"id", "date": "YYYY-MM-DD", "type": "in" | "out", "details", "amount", "added"}`
