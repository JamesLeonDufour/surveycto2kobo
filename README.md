# surveycto2kobo

Migrate a SurveyCTO project (form + submissions + attachments) to KoboToolbox,
preserving the raw submission XML — repeats, groups, attachments, and
`instanceID`s all intact — instead of round-tripping through flattened JSON.

There are two ways to use it:

- **A web app** (`streamlit_app.py`) — a point-and-click screen where you type
  your credentials, click *Scan*, tick the forms you want, and click
  *Transfer*. **Start here if you're not comfortable with the command line.**
- **A command-line tool** (`scto2kobo.py`) — the same functionality as
  scriptable commands, better for automation/CI.

## Quick start (web app — for beginners)

You need [Python 3.10+](https://www.python.org/downloads/) installed. Then, in a
terminal:

```bash
# 1. Download this project and go into its folder
git clone https://github.com/JamesLeonDufour/surveycto2kobo.git
cd surveycto2kobo

# 2. (Recommended) create an isolated Python environment
python -m venv .venv
source .venv/bin/activate      # on Windows: .venv\Scripts\activate

# 3. Install the requirements
pip install -r requirements.txt

# 4. Launch the app
streamlit run streamlit_app.py
```

Your browser opens automatically at `http://localhost:8501`. Then:

1. **Fill in the credentials** in the left sidebar:
   - **SurveyCTO** — your *server name* (just the part before
     `.surveycto.com`, e.g. `acme` if you log in at
     `https://acme.surveycto.com`), plus your username (email) and password.
   - **KoboToolbox** — the KPI URL (default `https://kf.kobotoolbox.org`, or
     `https://eu.kobotoolbox.org` for the EU server), the matching OpenRosa
     `kc` URL, your **API token** (KoboToolbox → *Account Settings* →
     *Security*, or visit `<KPI URL>/token/?format=json`), and your Kobo
     username and password.
2. Click **🔍 Scan forms** to list every SurveyCTO form and see which are
   already on Kobo.
3. **Tick the forms** you want to move and click **🚀 Start transfer**.

Nothing is saved to disk — the credentials you type live only in that browser
session.

> **Note:** the web app and the command-line tool share the same engine, so the
> [Caveats](#caveats-to-verify-on-your-first-run) below apply to both.

## Architecture

```
SurveyCTO                                    KoboToolbox
─────────                                    ───────────
XLSForm (exported from console)  ──sanitize──▶ POST /api/v2/imports/ → deploy asset
OpenRosa Briefcase API                         OpenRosa submission API
  /view/submissionList           ──rewrite ──▶ POST kc.../submission
  /view/downloadSubmission          form id      (XML + attachments, multipart)
  (+ media downloadUrls)
```

Why this design:

- SurveyCTO is ODK Aggregate–lineage, so it exposes the Briefcase API
  (`submissionList` / `downloadSubmission`) — that's how SurveyCTO Desktop
  itself pulls raw XML. This keeps repeat groups and `meta/instanceID` intact,
  so Kobo dedup works and re-runs are idempotent.
- Kobo's `kc` backend accepts standard OpenRosa submissions at
  `POST {KOBO_KC_URL}/submission`, so the script rewrites the form `id`
  attribute in each XML and POSTs with attachments. As of Kobo's June 2026
  release, submissions are matched to a form by **Kobo asset uid**, not the
  XLSForm's `id_string` — confirmed empirically against a live server (an
  `id_string` gets `No XForm matches the given query`; the asset uid gets
  `201`). The old `kc.../api/v1/submissions` REST endpoint this script
  originally used is gone (`410`, part of KoboCAT's v1 API being retired and
  folded into KPI as an `openrosa` app).
- The XLSForm needs sanitizing first: SurveyCTO-specific field types
  (`text audit`, `audio audit`, `sensor_*`, `comments`, `speed violations *`)
  break pyxform on Kobo's side.
- Form discovery (`scan`/`migrate-all`) uses SurveyCTO's documented v2 REST
  API, `GET /api/v2/forms/ids` — plain HTTP Basic Auth, returns a JSON array
  of form IDs. (Earlier versions of this script used the OpenRosa
  `/view/formList` endpoint, which 404s on current SurveyCTO servers — it's
  been retired in favor of the REST API.)
- Automated form deploy (`migrate-all`'s form step) logs into the SurveyCTO
  **console** the same way a browser does — CSRF token from `/index.html`,
  then `POST /login` — and calls the same undocumented endpoint the web UI
  uses to fetch a deployed form's XLSForm file
  (`GET /forms/{id}/files`). This isn't part of SurveyCTO's public API, but
  it's the same technique the actively-maintained
  [rsurveycto](https://github.com/agency-fund/rsurveycto) R package uses for
  exactly this purpose, and it's what makes unattended `.xlsx` retrieval
  possible at all — SurveyCTO has no public endpoint for the original
  XLSForm. Since it's undocumented, it can break if SurveyCTO changes the
  console; see [Caveats](#caveats-to-verify-on-your-first-run).

## Setup

```bash
pip install -r requirements.txt
cp .env.example .env   # then fill in the values
```

Required environment variables (see [.env.example](.env.example)):

```bash
SCTO_SERVER=yourserver                 # yourserver.surveycto.com
SCTO_USER=you@example.org
SCTO_PASS=********
SCTO_FORM_ID=household_survey_v3       # optional, only used as a default by single-form commands

KOBO_URL=https://kf.kobotoolbox.org    # or your private server kpi URL
KOBO_KC_URL=https://kc.kobotoolbox.org # matching kc/OpenRosa URL
KOBO_TOKEN=your_kpi_api_token          # from /token endpoint or account settings
KOBO_USER=kobo_username                # needed for OpenRosa basic auth
KOBO_PASS=********
```

If `python-dotenv` is installed (it's in requirements.txt), `.env` in the
working directory is loaded automatically — no need to `export` manually.

## Command-line usage (advanced)

Prefer the [web app](#quick-start-web-app--for-beginners) if you just want to
click through a migration. The commands below do the same thing, driven by
environment variables (from a `.env` file or your shell) instead of the sidebar
form, which makes them scriptable for automation and CI.

### Migrate every form in the account

```bash
# See every SurveyCTO form and whether it's already deployed on Kobo:
python scto2kobo.py scan

# Migrate form + data for all of them (prompts for confirmation first):
python scto2kobo.py migrate-all

# Skip the confirmation prompt (e.g. in CI):
python scto2kobo.py migrate-all --yes

# Only touch specific forms, or exclude some:
python scto2kobo.py migrate-all --only household_survey_v3 endline_v2
python scto2kobo.py migrate-all --skip pilot_test_form

# Force re-import/deploy even for forms that already have a matching Kobo asset:
python scto2kobo.py migrate-all --redeploy
```

`migrate-all` matches each SurveyCTO form to a Kobo asset by comparing the
SCTO form ID to the Kobo asset's `id_string`. If a match already exists it's
reused (data-only); otherwise it attempts an unattended form deploy (see the
caveat above) before migrating data. Re-running `migrate-all` is safe —
already-deployed forms are picked up by the id_string match, and submission
push is idempotent per form.

### Migrate a single form

```bash
# 0. Export the XLSForm from the SurveyCTO console (Design → Download)

# Full migration in one shot:
python scto2kobo.py all --xlsform household_survey_v3.xlsx --form-id household_survey_v3

# Or run the steps separately:
python scto2kobo.py form --xlsform household_survey_v3.xlsx                                  # sanitize + import + deploy
python scto2kobo.py data --asset-uid aXXXXXXXXXXXXXXXXXXXX --form-id household_survey_v3     # pull + push submissions

# Re-run data only — idempotent (pushed.txt + instanceID dedup on Kobo's side):
python scto2kobo.py data --asset-uid aXXXXXXXXXXXXXXXXXXXX --form-id household_survey_v3
```

`--form-id` defaults to the `SCTO_FORM_ID` env var if set, so single-form
runs can omit it once that's configured.

Working files (sanitized/downloaded form, submission XML/media, push state)
are written to `./migration/<form_id>/` per form and are gitignored.

## Caveats to verify on your first run

- **Encrypted SCTO forms**: if the form uses a `public_key`, the Briefcase
  API returns encrypted envelopes — you'd need the private key and a decrypt
  step (ODK Briefcase logic). This isn't implemented here.
- **Removed SCTO-only fields and formulas**: `sanitize_xlsform` drops rows
  for SurveyCTO-only field types (`text audit`, `audio audit`, `comments`,
  `enumerator`, `sensor_statistic *`, `sensor_stream *`, `speed violations
  *`) and rows whose `calculation`/`relevance`/`constraint` calls a
  SurveyCTO-only XPath function with no ODK/JavaRosa equivalent — `duration()`,
  `phone-call-duration()`, `phone-call-log()`, `collect-is-phone-app()`,
  `enumerator-name()`, `enumerator-id()`, `device-info()`, `choice-label()`.
  (`calculate_here` fields are instead rewritten to plain `calculate`, since
  that has a direct equivalent.) Their data still rides along in the raw
  submission XML pushed to Kobo, but won't appear as labeled columns there.
  If Kobo's deploy still fails with `cannot handle function 'x'` for some
  other function, that's this list being incomplete — add it to
  `SCTO_ONLY_FUNCTIONS` in `scto2kobo.py`.
- `_submission_time` on Kobo will be the migration date, not the original —
  the original `SubmissionDate`/`endtime` fields inside the data are
  preserved though.
- The `downloadSubmission` selector format
  (`[@version=null and @uiVersion=null]`) is the standard Briefcase
  convention; if your SCTO server returns 404 there, some deployments want
  the actual version string instead.
- **Namespace stripping**: SurveyCTO's `downloadSubmission` response wraps
  the real instance data inside its own `http://opendatakit.org/submissions`
  envelope with no override, so every field in the embedded instance
  inherits that namespace too when parsed. Left as-is, Kobo can't map those
  namespaced fields to its (namespace-less) form schema and stores them
  under synthetic `ns0:`-prefixed columns instead of real field names —
  `scto_download_submission` strips it back off before saving. If a
  `data`/`migrate-all` run happened before this fix landed, the submissions
  it already pushed are stuck with the broken mapping — OpenRosa treats a
  resubmission of the same `instanceID` as a duplicate, not an update, so
  simply re-running `data` won't repair them. Delete those submissions from
  Kobo first, clear `pushed.txt` in that form's `migration/` folder, then
  re-run `data`.
- **`migrate-all`'s auto form deploy depends on an undocumented SurveyCTO
  console endpoint** (see Architecture above). If SurveyCTO changes it, the
  console login step will fail up front — `migrate-all` prints a warning and
  falls back to data-only migration for forms that already have a matching
  Kobo asset, listing everything else as needing a manual `.xlsx` export via
  `form --xlsform`. It also fails per-form for forms with no deployed
  version, or where the download is blocked (e.g. some encrypted-form
  configurations).
- `scan`/`migrate-all` only see forms the authenticated SCTO user can access,
  and only forms Kobo's `/api/v2/assets/` lists for the authenticated Kobo
  user — matching is by `id_string`, so a Kobo asset must have been
  **deployed** (not just created as a draft) with an id_string equal to the
  SurveyCTO form ID to be recognized as already migrated. A `migrate-all` run
  where the Kobo deploy step fails (e.g. an unhandled XPath function) still
  leaves behind an *undeployed* Kobo asset from the import step — `scan`
  won't match it on the next run, so you'll get a harmless duplicate unless
  you delete the orphaned draft from Kobo manually.
- Getting each deployed asset's `id_string` for that matching now costs one
  extra Kobo API call per deployed asset (`GET /api/v2/assets/{uid}/deployment/`)
  — the flat `deployment__identifier` field this used to read directly was
  removed from the asset-list response in the same June 2026 Kobo release
  that retired the v1 API. Fine for a modest number of forms; if `scan` feels
  slow on an account with hundreds of assets, that's why.

## Possible next iterations

- Concurrency (thread pool) for the pull/push loop.
- Retry with backoff on 5xx.
- A `--dry-run` flag.
