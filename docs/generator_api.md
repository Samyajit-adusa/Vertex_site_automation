# BCI Template Generation – API Contract (v1)

Base URL (local): `http://localhost:8000`   ·   Interactive docs: `http://localhost:8000/docs`

All dates use **`YYYY-MM-DD`**. All Product Class Codes are sent as strings (numbers are accepted too).

---

## 1. `GET /product-class-codes`

Information for the Product Class Code input. Any code matching `code_pattern` can be generated. `product_class_codes` lists codes that have a description in the ATC Matrix, which the UI can offer as suggestions.

```json
{
  "product_class_codes": [
    { "code": "100005", "description": "Other Household Products" }
  ],
  "code_pattern": "^\\d{6}$",
  "legacies": [
    { "legacy": "Ahold", "rows": 781, "base_product_class_code": "100005" },
    { "legacy": "Delhaize", "rows": 1328, "base_product_class_code": "100005" }
  ],
  "master_errors": {}
}
```

`master_errors` lists master files that could not be read (the UI can show a banner).

---

## 2. `POST /generate-bci-template`

### Request

| Field | Type | Required | Notes |
|---|---|---|---|
| `product_class_codes` | array of string | yes | 1–50 codes, each 6 digits (limit and pattern in `config.json`). Duplicates are processed once. |
| `use_current_date` | boolean | no (default `false`) | `true` → backend uses today's date. |
| `document_date` | string `YYYY-MM-DD` | when `use_current_date` is `false` | Must be a real date. Future dates are rejected unless `allow_future` is enabled in config. |

```json
{
  "product_class_codes": ["100005", "100010"],
  "document_date": "2026-09-30",
  "use_current_date": false
}
```

### Response `200` – request accepted (check `status` for the outcome)

```json
{
  "request_id": "8099bdf067e3",
  "document_date": "2026-09-30",
  "date_mode": "CUSTOM",
  "status": "PARTIAL_SUCCESS",
  "warnings": ["Duplicate Product Class Code 100005 ignored (processed once)"],
  "results": [
    {
      "product_class_code": "100005",
      "description": "Other Household Products",
      "document_date": "2026-09-30",
      "status": "SUCCESS",
      "templates": [
        {
          "legacy": "Ahold + Delhaize",
          "status": "SUCCESS",
          "action": "CREATED",
          "file_name": "ATC_100005_Other_Household_Products_BCI.xlsx",
          "file_path": "2026-09-30/ATC_100005_Other_Household_Products_BCI.xlsx",
          "row_count": 2109,
          "legacies": [
            { "legacy": "Ahold", "row_count": 781, "base_product_class_code": "100005",
              "source_file": "ATC_100005_Other_Household_Products_BCI_Ahold.xlsx" },
            { "legacy": "Delhaize", "row_count": 1328, "base_product_class_code": "100005",
              "source_file": "ATC_100005_Other_Household_Products_BCI_Delhaize.xlsx" }
          ],
          "sha256": "f6bfdea0…"
        }
      ],
      "warnings": ["Delhaize: Duplicate Document Numbers (carried over from the approved template): ['HBS-100005']"]
    },
    {
      "product_class_code": "12AB",
      "document_date": "2026-09-30",
      "status": "FAILED",
      "templates": [],
      "warnings": [],
      "error": { "code": "INVALID_PRODUCT_CLASS_CODE", "message": "Invalid Product Class Code '12AB': must match ^\\d{6}$" }
    }
  ]
}
```

`templates` holds **one file per code** (all legacies combined). With `"combine_legacies": false` in config it holds one entry per legacy instead, each with its own `file_name`.

**Statuses** – at request, code and template level:

| Value | Meaning |
|---|---|
| `SUCCESS` | Everything below it succeeded |
| `PARTIAL_SUCCESS` | Some succeeded, some failed |
| `FAILED` | Nothing succeeded; see `error` |

**`action`** (idempotency) – rerunning the same code + date never creates duplicates:

| Value | Meaning |
|---|---|
| `CREATED` | New file written |
| `UNCHANGED` | Identical file already existed; nothing written |
| `REPLACED` | File existed with different content (master changed) and was replaced. With `"on_existing": "error"` in config this becomes a `TEMPLATE_EXISTS_WITH_DIFFERENT_CONTENT` failure instead. |

### Response `400` – request rejected, nothing processed

```json
{ "status": "FAILED", "error": { "code": "INVALID_DOCUMENT_DATE",
  "message": "Invalid document_date '2026-02-30'. Expected a real date in format YYYY-MM-DD" } }
```

`422` is returned by the framework when the JSON body has the wrong shape (e.g. `product_class_codes` missing or not a list).

---

## 3. `GET /bci-templates/{file_path}`

Downloads a generated file, using `file_path` from the generate response, e.g.
`GET /bci-templates/2026-09-30/ATC_100005_Other_Household_Products_BCI.xlsx`. `404` if it doesn't exist.

## 4. `GET /health`  → `{"status": "ok"}`

---

## Error codes

| Code | Level | When |
|---|---|---|
| `EMPTY_PRODUCT_CLASS_CODES` | request (400) | List missing or empty |
| `TOO_MANY_PRODUCT_CLASS_CODES` | request (400) | Over `max_codes_per_request` |
| `MISSING_DOCUMENT_DATE` | request (400) | `use_current_date` false and no date |
| `INVALID_DOCUMENT_DATE` | request (400) | Wrong format or impossible date |
| `FUTURE_DOCUMENT_DATE` | request (400) | Future date while not allowed |
| `DOCUMENT_DATE_TOO_OLD` | request (400) | Older than `max_days_in_past` (if set) |
| `MISSING_PRODUCT_CLASS_CODE` | code | Blank entry in the list |
| `INVALID_PRODUCT_CLASS_CODE` | code | Doesn't match the configured pattern (6 digits) |
| `PRODUCT_CLASS_CODE_NOT_FOUND` | code | Not in the ATC Matrix – only when `require_in_atc_matrix` is `true` |
| `SOURCE_DATA_NOT_FOUND` | code / template | No master files, or the BCI Template tab has no rows |
| `SOURCE_DATA_UNAVAILABLE` | template | A legacy's master file is missing or couldn't be read – the combined file is not written |
| `TEMPLATE_VALIDATION_FAILED` | template | Generated rows failed checks – no file written |
| `TEMPLATE_EXISTS_WITH_DIFFERENT_CONTENT` | template | Only with `"on_existing": "error"` |
| `STORAGE_ERROR` | template | File couldn't be saved – no partial file left |
| `UNEXPECTED_ERROR` | template | Anything else; logged with a stack trace |
| `ALL_TEMPLATES_FAILED` | code | Every legacy failed for that code |
