# Farmland buyer criteria form

A one-page form to send to buyers. Each submission lands in a **Buyers** tab of a Google Sheet, emails you a summary, and is ready for CBook to pull into its own Buyers tab.

```
Buyer opens link  ->  form (GitHub Pages)  ->  Apps Script  ->  Google Sheet "Buyers" tab  ->  CBook pulls new rows
                                                     \->  email summary to you
```

CBook stays private on Tailscale. It only reaches out to the Sheet. Nothing on the internet reaches into CBook.

## Files

| File | What it is |
| --- | --- |
| `index.html` | The form. Works on phones, saves a draft on the buyer's device, and checks the required fields. |
| `apps-script.gs` | Takes in submissions, writes rows, emails you, and serves new submissions to CBook. |

## Setup (about 10 minutes)

1. **Make the Sheet.** Create a Google Sheet called `Buyer criteria`. The script adds the `Buyers` tab and headers on the first submission.
2. **Add the script.** In the Sheet, go to Extensions > Apps Script. Replace the contents of `Code.gs` with `apps-script.gs` and save.
3. **Make CBook's pull key.** In the Apps Script editor, pick `makeCbookKey` and press Run. Approve the permissions it asks for, then copy the key from the log. You'll paste it into CBook later. It's saved in Script Properties, not in the code.
4. **Deploy.** Go to Deploy > New deployment > Web app. Set "Execute as" to **Me** and "Who has access" to **Anyone**, then Deploy. Copy the web app URL, which ends in `/exec`.
5. **Connect the form.** In `index.html`, set `const ENDPOINT = "<that /exec URL>";`.
6. **Publish.** Merge to `main`. GitHub Pages serves the form at `https://connorhaubursin-collab.github.io/outlook-bcc/buyer-criteria/`.
7. **Test it.** Fill it out once yourself and check that a row shows up and the email arrives.

If you change the script later, use Deploy > Manage deployments > Edit > New version. That keeps the same URL.

## Sending it

The form doesn't ask for contact details, because CBook already has them. Send each buyer a personal link that carries who they are and where the lead came from:

```
.../buyer-criteria/?first_name=Gavin&last_name=Smith&email=gavin@example.com&src=yolo-dec-2026
```

Supported: `first_name`, `last_name`, `company`, `email`, `phone`, `src`. With a valid `email`, the page shows "Prepared for Gavin Smith" and asks nothing about the person. Without one (for example, a forwarded plain link), it shows a small "Who's filling this out?" box with first name and email, both required, so every submission can still be matched to a contact by email.

## CBook integration (Buyers tab)

To build this in CBook's code:

**Pull.** Every 15 minutes, and from a "Sync" button on the Buyers tab, request:

```
GET <web app /exec URL>?key=<CBOOK_KEY>&since=<received_at of the newest submission CBook has>
-> { "ok": true, "count": 2, "items": [ <submission>, ... ] }
```

Apps Script answers with a redirect to `script.googleusercontent.com`, so the HTTP client has to follow redirects. Keep the URL and key in CBook's settings or env, not in code.

**Submission shape** (`form_version: 1`):

```json
{
  "form": "farmland-buyer-criteria",
  "form_version": 1,
  "submitted_at": "2026-12-21T18:04:11.000Z",
  "_received_at": "2026-12-21T18:04:12.345Z",
  "source": "yolo-dec-2026",
  "contact": {
    "first_name": "Gavin", "last_name": "", "company": "", "email": "gavin@example.com",
    "phone": "", "contact_pref": "Email", "buyer_type": "Private investor"
  },
  "criteria": {
    "property_types": ["Almonds", "Pistachios"], "planting": "Either",
    "acres_min": 80, "acres_max": 400,
    "budget_min": 2000000, "budget_max": 9000000, "max_per_acre": 25000,
    "counties": ["Fresno", "Madera"], "areas_note": "",
    "water_sources": ["District and wells both"], "sgma": "Some risk is fine at the right price",
    "irrigation": ["Drip or micro"], "districts": "",
    "timeline": "Within 6 months", "financing": "All cash", "proof_of_funds": "Ready to share",
    "exchange_deadline": "", "open_to": ["Off-market deals"],
    "notes": ""
  },
  "consent": true
}
```

Number fields are numbers or `null`. List fields are arrays. Everything else is a string, with `""` when left blank.

**Upsert rules.**
- Match the contact by email, case-insensitive. If there's no match, create the contact with contact type "Buyer". If there is one, add "Buyer" to its types and fill only blank name, company and phone fields. Never overwrite what's already in CBook.
- Store the criteria as one buyer profile per contact. A newer submission replaces the profile, and the old one stays in the contact's history.
- Log a note on the contact, for example "Buyer criteria received (src: yolo-dec-2026)".
- Use `_received_at` as the sync cursor. Skip any item CBook already holds with the same email and `submitted_at`, so a repeated pull adds nothing twice.

**Buyers tab.** A table with name, company, buyer type, crops, counties, acres, budget, max per acre, water, timeline and last updated. Add filters for crop, county, acreage and price per acre, so "who wants almonds in Madera under $25k an acre" is one click. Each row opens the contact.

**Later.** If CBook gets a public intake endpoint through Tailscale Funnel, point `ENDPOINT` at it and the Sheet becomes a backup. The submission shape stays the same.
