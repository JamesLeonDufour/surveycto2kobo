#!/usr/bin/env python3
"""
Migrate a SurveyCTO project (form + submissions + attachments) to KoboToolbox.

Usage:
  python scto2kobo.py scan
  python scto2kobo.py migrate-all [--yes] [--redeploy] [--only ID ...] [--skip ID ...]

  python scto2kobo.py form --xlsform household_survey_v3.xlsx
  python scto2kobo.py data --asset-uid aXXXXXXXXXXXXXXXXXXXX --form-id household_survey_v3
  python scto2kobo.py all  --xlsform household_survey_v3.xlsx --form-id household_survey_v3

Config is read from environment variables (see .env.example). If a `.env`
file is present in the working directory and python-dotenv is installed,
it is loaded automatically.
"""

import argparse
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
from pathlib import Path

import requests
from openpyxl import load_workbook

try:
    from dotenv import load_dotenv
    load_dotenv(override=True)
except ImportError:
    pass

# ── Config ────────────────────────────────────────────────────────────────────
REQUIRED_VARS = [
    "SCTO_SERVER", "SCTO_USER", "SCTO_PASS",
    "KOBO_URL", "KOBO_KC_URL", "KOBO_TOKEN", "KOBO_USER", "KOBO_PASS",
]


def require_env(name: str) -> str:
    val = os.environ.get(name)
    if not val:
        sys.exit(f"Missing required environment variable: {name} (see .env.example)")
    return val


def build_config(
    scto_server: str,
    scto_user: str,
    scto_pass: str,
    kobo_url: str,
    kobo_kc_url: str,
    kobo_token: str,
    kobo_user: str,
    kobo_pass: str,
    scto_form_id: str | None = None,
) -> dict:
    """
    Assemble the config dict every command function consumes, from explicit
    values rather than the environment. Used by both `load_config` (env-driven
    CLI) and the Streamlit app (form-driven UI), so the SCTO base URL and the
    trailing-slash normalisation live in exactly one place.
    """
    return {
        "SCTO_SERVER": scto_server,
        "SCTO_USER": scto_user,
        "SCTO_PASS": scto_pass,
        "SCTO_BASE": f"https://{scto_server}.surveycto.com",
        "KOBO_URL": kobo_url.rstrip("/"),
        "KOBO_KC_URL": kobo_kc_url.rstrip("/"),
        "KOBO_TOKEN": kobo_token,
        "KOBO_USER": kobo_user,
        "KOBO_PASS": kobo_pass,
        # Legacy/optional: only needed as a default form id for the single-form
        # `data` / `all` commands. `scan` / `migrate-all` discover form ids.
        "SCTO_FORM_ID": scto_form_id,
    }


def load_config():
    values = {name: require_env(name) for name in REQUIRED_VARS}
    return build_config(
        scto_server=values["SCTO_SERVER"],
        scto_user=values["SCTO_USER"],
        scto_pass=values["SCTO_PASS"],
        kobo_url=values["KOBO_URL"],
        kobo_kc_url=values["KOBO_KC_URL"],
        kobo_token=values["KOBO_TOKEN"],
        kobo_user=values["KOBO_USER"],
        kobo_pass=values["KOBO_PASS"],
        scto_form_id=os.environ.get("SCTO_FORM_ID"),
    )


OPENROSA_HEADERS = {"X-OpenRosa-Version": "1.0"}
SUBMISSION_NS = {"or": "http://opendatakit.org/submissions"}

# SurveyCTO-only field types that pyxform/Kobo will reject. sensor_statistic
# and sensor_stream carry a parameter suffix (e.g. "sensor_statistic
# mean_sound_level"), so these are matched by prefix, not exact value.
SCTO_ONLY_TYPES = {
    "text audit", "audio audit", "comments", "enumerator",
    "speed violations count", "speed violations list", "speed violations audit",
}
SCTO_ONLY_TYPE_PREFIXES = ("sensor_statistic", "sensor_stream")

# SurveyCTO-only XPath functions with no ODK/JavaRosa equivalent, so pyxform's
# ODK Validate step rejects any calculate/constraint/relevance that calls
# them ("cannot handle function 'x'"). Rows using them are dropped rather
# than sanitized, since there's no portable substitute for e.g. duration().
SCTO_ONLY_FUNCTIONS = (
    "duration", "phone-call-duration", "phone-call-log",
    "collect-is-phone-app", "enumerator-name", "enumerator-id",
    "device-info", "choice-label",
)
SCTO_ONLY_FUNCTION_RE = re.compile(
    r"(?:" + "|".join(re.escape(f) for f in SCTO_ONLY_FUNCTIONS) + r")\s*\(", re.IGNORECASE
)
# SurveyCTO-only survey-sheet type that pyxform doesn't recognize at all but
# has a direct XLSForm equivalent, so it's rewritten instead of dropped.
CALCULATE_HERE_TYPE = "calculate_here"


# ── SurveyCTO: discover forms ────────────────────────────────────────────────
def scto_list_forms(cfg: dict) -> list[dict]:
    """List every form ID visible to this account via the documented v2 REST API."""
    auth = (cfg["SCTO_USER"], cfg["SCTO_PASS"])
    r = requests.get(f"{cfg['SCTO_BASE']}/api/v2/forms/ids", auth=auth)
    r.raise_for_status()
    return [{"formID": form_id} for form_id in r.json()]


# ── SurveyCTO: console session (undocumented, used to fetch the actual
# XLSForm — SurveyCTO's public REST API has no endpoint for this). Mirrors
# the approach used by the actively-maintained rsurveycto R package:
# https://github.com/agency-fund/rsurveycto ────────────────────────────────
def scto_console_login(cfg: dict) -> tuple:
    session = requests.Session()
    r = session.get(f"{cfg['SCTO_BASE']}/index.html")
    csrf_token = r.headers.get("x-csrf-token")
    if not csrf_token:
        raise RuntimeError("could not obtain CSRF token from SurveyCTO console (index.html)")

    session.post(
        f"{cfg['SCTO_BASE']}/login",
        params={"spring-security-redirect": "/"},
        data={"username": cfg["SCTO_USER"], "password": cfg["SCTO_PASS"], "csrf_token": csrf_token},
    )
    if "JSESSIONID" not in session.cookies.get_dict():
        raise RuntimeError("SurveyCTO console login failed (no session cookie returned) - check credentials")
    return session, csrf_token


def scto_deployed_xlsform_link(session: requests.Session, csrf_token: str, cfg: dict, form_id: str) -> str | None:
    r = session.get(
        f"{cfg['SCTO_BASE']}/forms/{form_id}/files",
        params={"t": int(time.time() * 1000)},
        headers={"x-csrf-token": csrf_token},
    )
    r.raise_for_status()
    definition_file = (r.json().get("deployedGroupFiles") or {}).get("definitionFile")
    if isinstance(definition_file, list):
        definition_file = definition_file[0] if definition_file else None
    return (definition_file or {}).get("downloadLink")


# ── Kobo: discover existing assets ───────────────────────────────────────────
def kobo_asset_id_string(asset_uid: str, cfg: dict) -> str | None:
    """
    The XLSForm's own form_id, as recorded in the deployed version's settings.
    Kobo's asset-list endpoint no longer exposes this directly (the
    `deployment__identifier` field was removed along with the v1 API) so it
    has to be read per-asset from the deployment sub-resource. This is purely
    for matching a SurveyCTO form to a previously-migrated Kobo asset — it is
    NOT what OpenRosa submissions are routed by anymore (that's the asset uid
    itself, see push_to_kobo).
    """
    headers = {"Authorization": f"Token {cfg['KOBO_TOKEN']}"}
    r = requests.get(f"{cfg['KOBO_URL']}/api/v2/assets/{asset_uid}/deployment/?format=json", headers=headers)
    if r.status_code != 200:
        return None
    try:
        return r.json()["asset"]["content"]["settings"]["id_string"]
    except (KeyError, TypeError):
        return None


def kobo_list_assets(cfg: dict) -> list[dict]:
    headers = {"Authorization": f"Token {cfg['KOBO_TOKEN']}"}
    url = f"{cfg['KOBO_URL']}/api/v2/assets/?format=json&limit=100"
    assets = []
    while url:
        r = requests.get(url, headers=headers)
        r.raise_for_status()
        payload = r.json()
        for item in payload.get("results", []):
            uid = item.get("uid")
            active = bool(item.get("deployment__active"))
            id_string = kobo_asset_id_string(uid, cfg) if active else None
            assets.append({
                "uid": uid,
                "name": item.get("name"),
                "id_string": id_string,
                "active": active,
            })
        url = payload.get("next")
    return assets


# ── Step 1: sanitize XLSForm ─────────────────────────────────────────────────
def sanitize_xlsform(src: Path, workdir: Path) -> Path:
    wb = load_workbook(src)
    survey = wb["survey"]
    header = [c.value for c in survey[1]]
    type_col = header.index("type") + 1
    formula_cols = [
        header.index(name) + 1 for name in ("calculation", "relevance", "constraint")
        if name in header
    ]

    removed = []
    converted = 0
    # iterate bottom-up so row deletion is safe
    for row in range(survey.max_row, 1, -1):
        t = survey.cell(row=row, column=type_col).value
        t_norm = str(t).strip().lower() if t else ""

        if t_norm in SCTO_ONLY_TYPES or t_norm.startswith(SCTO_ONLY_TYPE_PREFIXES):
            removed.append(str(t).strip())
            survey.delete_rows(row)
            continue

        formula_hit = None
        for col in formula_cols:
            val = survey.cell(row=row, column=col).value
            if val and SCTO_ONLY_FUNCTION_RE.search(str(val)):
                formula_hit = str(val).strip()
                break
        if formula_hit:
            name = survey.cell(row=row, column=header.index("name") + 1).value
            removed.append(f"{t_norm or 'field'} '{name}' (formula: {formula_hit})")
            survey.delete_rows(row)
            continue

        if t_norm == CALCULATE_HERE_TYPE:
            survey.cell(row=row, column=type_col).value = "calculate"
            converted += 1

    # drop public_key (SCTO encryption) from settings if present
    if "settings" in wb.sheetnames:
        st = wb["settings"]
        sheader = [c.value for c in st[1]]
        if "public_key" in sheader:
            st.cell(row=2, column=sheader.index("public_key") + 1).value = None

    out = workdir / f"{src.stem}_kobo.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(
        f"[form] sanitized XLSForm -> {out}  "
        f"(removed {len(removed)} SCTO-only rows: {removed}; "
        f"converted {converted} calculate_here -> calculate)"
    )
    return out


# ── Step 2: import + deploy on Kobo ──────────────────────────────────────────
def kobo_import_and_deploy(form_file: Path, cfg: dict) -> str:
    """Upload an XLSForm (.xlsx) or XForm (.xml) file and deploy it as a Kobo asset."""
    headers = {"Authorization": f"Token {cfg['KOBO_TOKEN']}"}
    with open(form_file, "rb") as f:
        r = requests.post(
            f"{cfg['KOBO_URL']}/api/v2/imports/",
            headers=headers,
            files={"file": (form_file.name, f)},
            data={"library": "false", "name": form_file.stem},
        )
    r.raise_for_status()
    import_url = r.json()["url"]

    # poll import
    for _ in range(30):
        st = requests.get(import_url, headers=headers).json()
        if st["status"] == "complete":
            uid = st["messages"]["created"][0]["uid"]
            break
        if st["status"] == "error":
            raise RuntimeError(f"Kobo import failed: {st['messages']}")
        time.sleep(2)
    else:
        raise RuntimeError("Kobo import timed out")

    print(f"[form] asset created: {uid}")
    r = requests.post(
        f"{cfg['KOBO_URL']}/api/v2/assets/{uid}/deployment/",
        headers=headers,
        data={"active": True},
    )
    r.raise_for_status()
    print(f"[form] deployed: {cfg['KOBO_URL']}/#/forms/{uid}")
    return uid


def auto_deploy_form(form_id: str, cfg: dict, workdir: Path, session: requests.Session, csrf_token: str) -> str:
    """
    Unattended form deploy for `migrate-all`: fetch the deployed XLSForm
    through SurveyCTO's console session API (undocumented but stable enough
    that rsurveycto relies on it), sanitize it, then import + deploy to Kobo.
    Raises if the form has no deployed definition, is encrypted in a way
    that blocks download, or the console API rejects the session.
    """
    download_link = scto_deployed_xlsform_link(session, csrf_token, cfg, form_id)
    if not download_link:
        raise RuntimeError("no deployed XLSForm definition found via SurveyCTO console API")

    auth = (cfg["SCTO_USER"], cfg["SCTO_PASS"])
    r = requests.get(download_link, auth=auth)
    r.raise_for_status()

    ext = "xlsx" if re.search(r"\.xlsx", download_link, re.I) else "xls"
    workdir.mkdir(parents=True, exist_ok=True)
    xlsform_path = workdir / f"{form_id}.{ext}"
    xlsform_path.write_bytes(r.content)

    return kobo_import_and_deploy(sanitize_xlsform(xlsform_path, workdir), cfg)


# ── Step 3: pull raw XML submissions from SurveyCTO (Briefcase API) ──────────
def scto_list_instance_ids(cfg: dict, form_id: str):
    auth = (cfg["SCTO_USER"], cfg["SCTO_PASS"])
    cursor = ""
    while True:
        r = requests.get(
            f"{cfg['SCTO_BASE']}/view/submissionList",
            params={"formId": form_id, "numEntries": 100, "cursor": cursor},
            auth=auth, headers=OPENROSA_HEADERS,
        )
        r.raise_for_status()
        root = ET.fromstring(r.content)
        ids = [e.text for e in root.findall(".//or:idList/or:id", SUBMISSION_NS)]
        if not ids:  # some servers omit namespace
            ids = [e.text for e in root.iter() if e.tag.endswith("}id") or e.tag == "id"]
        yield from ids
        new_cursor_el = root.find(".//or:resumptionCursor", SUBMISSION_NS)
        new_cursor = new_cursor_el.text if new_cursor_el is not None else None
        if not ids or not new_cursor or new_cursor == cursor:
            break
        cursor = new_cursor


def strip_namespaces(elem: ET.Element) -> ET.Element:
    """
    SurveyCTO's downloadSubmission response wraps the real instance data
    inside its own `http://opendatakit.org/submissions` envelope, and since
    that's declared as the default xmlns with no override, ElementTree
    inherits it onto every element of the embedded instance too - not just
    the wrapper. Serialized as-is, every field in the submission ends up in
    that namespace, which doesn't match the (namespace-less) form Kobo
    deployed, so Kobo can't map fields to its schema and dumps them under a
    synthetic `ns0:` prefix instead of real column names. Stripping the
    namespace back off restores what an actual OpenRosa client would send.
    """
    for e in elem.iter():
        if "}" in e.tag:
            e.tag = e.tag.split("}", 1)[1]
    return elem


def scto_download_submission(instance_id: str, cfg: dict, form_id: str, xml_dir: Path, media_dir: Path) -> tuple[Path, list[Path]]:
    auth = (cfg["SCTO_USER"], cfg["SCTO_PASS"])
    xml_dir.mkdir(parents=True, exist_ok=True)
    media_dir.mkdir(parents=True, exist_ok=True)
    form_sel = (
        f"{form_id}[@version=null and @uiVersion=null]"
        f"/data[@key={instance_id}]"
    )
    r = requests.get(
        f"{cfg['SCTO_BASE']}/view/downloadSubmission",
        params={"formId": form_sel},
        auth=auth, headers=OPENROSA_HEADERS,
    )
    r.raise_for_status()
    root = ET.fromstring(r.content)

    # instance XML is the first child of <data> wrapper
    data_el = next(e for e in root.iter() if e.tag.endswith("}data") or e.tag == "data")
    instance_el = strip_namespaces(list(data_el)[0])
    safe = re.sub(r"[^A-Za-z0-9_-]", "_", instance_id)
    xml_path = xml_dir / f"{safe}.xml"
    xml_path.write_bytes(ET.tostring(instance_el, encoding="utf-8"))

    media_paths = []
    for mf in (e for e in root.iter() if e.tag.endswith("}mediaFile")):
        fname = next(c.text for c in mf if c.tag.endswith("}filename"))
        url = next(c.text for c in mf if c.tag.endswith("}downloadUrl"))
        mpath = media_dir / safe / fname
        mpath.parent.mkdir(parents=True, exist_ok=True)
        if not mpath.exists():
            mr = requests.get(url, auth=auth, headers=OPENROSA_HEADERS)
            mr.raise_for_status()
            mpath.write_bytes(mr.content)
        media_paths.append(mpath)
    return xml_path, media_paths


# ── Step 4: rewrite + push to Kobo ───────────────────────────────────────────
def rewrite_form_id(xml_path: Path, asset_uid: str) -> bytes:
    # Kobo's OpenRosa backend now routes submissions by asset uid (not the
    # XLSForm's id_string) — confirmed against a live server: an id_string
    # here gets "No XForm matches the given query", the asset uid gets 201.
    tree = ET.parse(xml_path)
    root = tree.getroot()
    root.set("id", asset_uid)
    root.attrib.pop("version", None)   # Kobo will accept versionless
    return ET.tostring(root, encoding="utf-8")


def push_to_kobo(xml_bytes: bytes, media_paths: list[Path], cfg: dict) -> int:
    auth = (cfg["KOBO_USER"], cfg["KOBO_PASS"])
    files = [("xml_submission_file", ("submission.xml", xml_bytes, "text/xml"))]
    for m in media_paths:
        files.append((m.name, (m.name, m.read_bytes(), "application/octet-stream")))
    r = requests.post(
        f"{cfg['KOBO_KC_URL']}/submission",
        auth=auth, headers=OPENROSA_HEADERS, files=files,
    )
    return r.status_code


def migrate_data(asset_uid: str, cfg: dict, workdir: Path, form_id: str):
    xml_dir = workdir / "submissions"
    media_dir = workdir / "media"
    state_file = workdir / "pushed.txt"

    print(f"[data:{form_id}] target Kobo asset: {asset_uid}")
    workdir.mkdir(parents=True, exist_ok=True)
    pushed = set(state_file.read_text().splitlines()) if state_file.exists() else set()

    ok = dup = fail = 0
    for iid in scto_list_instance_ids(cfg, form_id):
        if iid in pushed:
            continue
        try:
            xml_path, media = scto_download_submission(iid, cfg, form_id, xml_dir, media_dir)
            code = push_to_kobo(rewrite_form_id(xml_path, asset_uid), media, cfg)
            if code in (201, 202):          # 202 = duplicate instanceID
                ok += code == 201
                dup += code == 202
                with state_file.open("a") as f:
                    f.write(iid + "\n")
                print(f"[data:{form_id}] {iid} -> {code}")
            else:
                fail += 1
                print(f"[data:{form_id}] {iid} -> HTTP {code} FAILED", file=sys.stderr)
        except Exception as e:
            fail += 1
            print(f"[data:{form_id}] {iid} -> ERROR {e}", file=sys.stderr)
    print(f"[data:{form_id}] done: {ok} created, {dup} duplicates skipped, {fail} failed")


# ── scan / migrate-all ───────────────────────────────────────────────────────
def cmd_scan(cfg: dict):
    scto_forms = scto_list_forms(cfg)
    kobo_assets = kobo_list_assets(cfg)
    by_idstring = {a["id_string"]: a for a in kobo_assets if a["id_string"]}

    print(f"[scan] {len(scto_forms)} form(s) found on {cfg['SCTO_SERVER']}.surveycto.com\n")
    for f in scto_forms:
        match = by_idstring.get(f["formID"])
        status = f"already deployed -> Kobo asset {match['uid']}" if match else "not yet on Kobo"
        print(f"  {f['formID']:<40} {status}")
    return scto_forms, by_idstring


def cmd_migrate_all(cfg: dict, args):
    scto_forms, by_idstring = cmd_scan(cfg)
    if not scto_forms:
        print("[migrate-all] no forms found, nothing to do")
        return

    if args.only:
        wanted = set(args.only)
        scto_forms = [f for f in scto_forms if f["formID"] in wanted]
    if args.skip:
        skip = set(args.skip)
        scto_forms = [f for f in scto_forms if f["formID"] not in skip]

    if not scto_forms:
        print("[migrate-all] no forms left after --only/--skip filtering")
        return

    if not args.yes:
        resp = input(f"\nMigrate {len(scto_forms)} form(s) to Kobo? [y/N] ").strip().lower()
        if resp != "y":
            print("[migrate-all] aborted")
            return

    session = csrf_token = None
    try:
        session, csrf_token = scto_console_login(cfg)
    except Exception as e:
        print(f"[migrate-all] SurveyCTO console login failed, auto form deploy disabled: {e}", file=sys.stderr)
        print("[migrate-all] forms without an existing Kobo asset will need a manual --xlsform export\n")

    results = []
    needs_manual = []
    for f in scto_forms:
        form_id = f["formID"]
        workdir = Path("./migration") / form_id
        print(f"\n=== {form_id} ===")

        existing = by_idstring.get(form_id)
        if existing and not args.redeploy:
            uid = existing["uid"]
            print(f"[{form_id}] using existing Kobo asset {uid}")
        elif session is None:
            print(f"[{form_id}] no console session available, skipping auto deploy")
            print(
                f"[{form_id}] export the .xlsx manually from the SCTO console "
                f"(Design -> Download) and run:\n"
                f"    python scto2kobo.py form --xlsform {form_id}.xlsx\n"
                f"    python scto2kobo.py data --asset-uid <new_uid> --form-id {form_id}"
            )
            needs_manual.append(form_id)
            results.append((form_id, "form-failed"))
            continue
        else:
            try:
                uid = auto_deploy_form(form_id, cfg, workdir, session, csrf_token)
            except Exception as e:
                print(f"[{form_id}] auto form deploy FAILED: {e}", file=sys.stderr)
                print(
                    f"[{form_id}] export the .xlsx manually from the SCTO console "
                    f"(Design -> Download) and run:\n"
                    f"    python scto2kobo.py form --xlsform {form_id}.xlsx\n"
                    f"    python scto2kobo.py data --asset-uid <new_uid> --form-id {form_id}"
                )
                needs_manual.append(form_id)
                results.append((form_id, "form-failed"))
                continue

        try:
            migrate_data(uid, cfg, workdir, form_id)
            results.append((form_id, "ok"))
        except Exception as e:
            print(f"[{form_id}] data migration FAILED: {e}", file=sys.stderr)
            results.append((form_id, "data-failed"))

    print("\n[migrate-all] summary:")
    for form_id, status in results:
        print(f"  {form_id}: {status}")
    if needs_manual:
        print(f"\n[migrate-all] {len(needs_manual)} form(s) need a manual XLSForm export: {', '.join(needs_manual)}")


# ── CLI ──────────────────────────────────────────────────────────────────────
def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="command", required=True)

    p_form = sub.add_parser("form", help="Sanitize + import + deploy a single XLSForm to Kobo")
    p_form.add_argument("--xlsform", type=Path, required=True, help="XLSForm exported from SurveyCTO console")

    p_data = sub.add_parser("data", help="Pull SurveyCTO submissions for one form and push to a Kobo asset")
    p_data.add_argument("--asset-uid", required=True, help="Existing Kobo asset UID")
    p_data.add_argument("--form-id", help="SurveyCTO form ID (defaults to SCTO_FORM_ID env var)")

    p_all = sub.add_parser("all", help="form + data for a single form")
    p_all.add_argument("--xlsform", type=Path, required=True)
    p_all.add_argument("--form-id", help="SurveyCTO form ID (defaults to SCTO_FORM_ID env var)")

    sub.add_parser("scan", help="List every SurveyCTO form and whether it's already on Kobo")

    p_migrate_all = sub.add_parser(
        "migrate-all",
        help="Discover every SurveyCTO form and migrate form + data for all of them",
    )
    p_migrate_all.add_argument("--yes", action="store_true", help="Skip the confirmation prompt")
    p_migrate_all.add_argument(
        "--redeploy", action="store_true",
        help="Re-import/deploy even for forms that already have a matching Kobo asset",
    )
    p_migrate_all.add_argument("--only", nargs="+", metavar="FORM_ID", help="Restrict to these SurveyCTO form IDs")
    p_migrate_all.add_argument("--skip", nargs="+", metavar="FORM_ID", help="Exclude these SurveyCTO form IDs")

    args = p.parse_args()
    cfg = load_config()

    if args.command == "form":
        if not args.xlsform.exists():
            sys.exit(f"XLSForm not found: {args.xlsform}")
        workdir = Path("./migration") / args.xlsform.stem
        kobo_import_and_deploy(sanitize_xlsform(args.xlsform, workdir), cfg)

    elif args.command == "data":
        form_id = args.form_id or cfg.get("SCTO_FORM_ID")
        if not form_id:
            sys.exit("--form-id is required (or set SCTO_FORM_ID)")
        workdir = Path("./migration") / form_id
        migrate_data(args.asset_uid, cfg, workdir, form_id)

    elif args.command == "all":
        form_id = args.form_id or cfg.get("SCTO_FORM_ID")
        if not form_id:
            sys.exit("--form-id is required (or set SCTO_FORM_ID)")
        if not args.xlsform.exists():
            sys.exit(f"XLSForm not found: {args.xlsform}")
        workdir = Path("./migration") / form_id
        uid = kobo_import_and_deploy(sanitize_xlsform(args.xlsform, workdir), cfg)
        migrate_data(uid, cfg, workdir, form_id)

    elif args.command == "scan":
        cmd_scan(cfg)

    elif args.command == "migrate-all":
        cmd_migrate_all(cfg, args)


if __name__ == "__main__":
    main()
