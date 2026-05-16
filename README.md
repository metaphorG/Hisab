# Paytm Spend Analytics

A dark, mobile-friendly React dashboard for Paytm UPI statement analytics.

## Features

- Password gate with password `A`
- Excel upload for Paytm statement files
- Duplicate-safe merging for overlapping statement periods
- Compact JSON storage designed for JSONBin limits
- Tag correction from the dashboard with existing tags plus newly typed tags
- Spend analytics by month, tag, account, payment count, and search filters
- Browser fallback storage when JSONBin is not configured

## JSONBin setup

Create a bin on JSONBin with this starting content:

```json
{
  "version": 1,
  "updatedAt": null,
  "transactions": [],
  "tagRules": {}
}
```

In Vercel, add these environment variables:

- `JSONBIN_API_KEY`
- `JSONBIN_BIN_ID`

The app saves only compact transaction objects, not the raw workbook. A transaction ID is made from UPI reference number first, order ID second, and a date/time/payee/account/amount fingerprint otherwise.

## Deploy on Vercel

This repo is static React plus one Vercel serverless function. No build command is required.

1. Import the GitHub repo into Vercel.
2. Leave build command blank.
3. Leave output directory blank.
4. Add the JSONBin environment variables.
5. Deploy.

## Local use

Open `index.html` directly for a quick preview, or run with Vercel CLI if it is installed:

```bash
vercel dev
```
