#!/usr/bin/env python3
"""
Streamlit front-end for scto2kobo.

A point-and-click wrapper around the same migration functions the CLI uses:
enter your SurveyCTO and KoboToolbox credentials, scan the account to see
every form and whether it's already on Kobo, pick the ones you want, and
transfer them (form definition + submissions + attachments).

Run with:
    streamlit run streamlit_app.py
"""

import contextlib
import io
from pathlib import Path

import streamlit as st

import scto2kobo as core

st.set_page_config(page_title="SurveyCTO → KoboToolbox", page_icon="📤", layout="wide")


# ── helpers ───────────────────────────────────────────────────────────────────
def build_cfg_from_inputs() -> dict:
    """Read the credential widgets out of session_state into a core config dict."""
    return core.build_config(
        scto_server=st.session_state.get("scto_server", "").strip(),
        scto_user=st.session_state.get("scto_user", "").strip(),
        scto_pass=st.session_state.get("scto_pass", ""),
        kobo_url=st.session_state.get("kobo_url", "").strip(),
        kobo_kc_url=st.session_state.get("kobo_kc_url", "").strip(),
        kobo_token=st.session_state.get("kobo_token", "").strip(),
        kobo_user=st.session_state.get("kobo_user", "").strip(),
        kobo_pass=st.session_state.get("kobo_pass", ""),
    )


def credentials_filled() -> bool:
    required = [
        "scto_server", "scto_user", "scto_pass",
        "kobo_url", "kobo_kc_url", "kobo_token", "kobo_user", "kobo_pass",
    ]
    return all(str(st.session_state.get(k, "")).strip() for k in required)


def migrate_one(cfg, form_id, existing_uid, redeploy, session, csrf_token) -> str:
    """
    Migrate a single form and return everything the underlying functions
    printed. Mirrors one iteration of the CLI's `migrate-all` loop, minus the
    interactive confirmation.
    """
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
        workdir = Path("./migration") / form_id
        if existing_uid and not redeploy:
            uid = existing_uid
            print(f"[{form_id}] using existing Kobo asset {uid}")
        else:
            if session is None:
                raise RuntimeError(
                    "this form has no Kobo asset yet and the SurveyCTO console "
                    "login failed, so its XLSForm can't be fetched automatically. "
                    "Export the .xlsx from the SurveyCTO console and use the CLI's "
                    "`form` command, or fix the SurveyCTO credentials and rescan."
                )
            uid = core.auto_deploy_form(form_id, cfg, workdir, session, csrf_token)
        core.migrate_data(uid, cfg, workdir, form_id)
    return buf.getvalue()


# ── sidebar: credentials ──────────────────────────────────────────────────────
with st.sidebar:
    st.header("🔐 Credentials")
    st.caption("Nothing is saved to disk — values live only in this browser session.")

    st.subheader("SurveyCTO")
    st.text_input(
        "Server name", key="scto_server",
        placeholder="yourserver",
        help="Just the subdomain. If you log in at https://acme.surveycto.com, enter `acme`.",
    )
    st.text_input("Username (email)", key="scto_user", placeholder="you@example.org")
    st.text_input("Password", key="scto_pass", type="password")

    st.subheader("KoboToolbox")
    st.text_input(
        "KPI URL", key="kobo_url", value="https://kf.kobotoolbox.org",
        help="The main Kobo web address. Use https://eu.kobotoolbox.org for the EU server, "
             "or your organisation's private server URL.",
    )
    st.text_input(
        "OpenRosa (kc) URL", key="kobo_kc_url", value="https://kc.kobotoolbox.org",
        help="The matching data-collection URL. Usually the KPI URL with `kf` replaced by `kc`.",
    )
    st.text_input(
        "API token", key="kobo_token", type="password",
        help="Find it at Account Settings → Security, or at <KPI URL>/token/?format=json",
    )
    st.text_input("Kobo username", key="kobo_user")
    st.text_input("Kobo password", key="kobo_pass", type="password")


# ── main ──────────────────────────────────────────────────────────────────────
st.title("📤 SurveyCTO → KoboToolbox migration")
st.markdown(
    "Transfer forms, submissions, and attachments from a SurveyCTO account to "
    "KoboToolbox. Fill in your credentials in the sidebar, **scan** to list your "
    "forms, then pick which ones to transfer."
)

if not credentials_filled():
    st.info("👈 Enter all credentials in the sidebar to get started.")
    st.stop()

# Step 1 — scan
st.header("1. Scan your account")
st.caption(
    "Lists every SurveyCTO form your account can see and checks whether each one "
    "is already deployed on Kobo (matched by form ID)."
)
if st.button("🔍 Scan forms", type="primary"):
    cfg = build_cfg_from_inputs()
    with st.spinner("Talking to SurveyCTO and KoboToolbox…"):
        try:
            scto_forms = core.scto_list_forms(cfg)
            kobo_assets = core.kobo_list_assets(cfg)
        except Exception as e:  # noqa: BLE001 - surface any API/auth error to the user
            st.session_state.pop("scan_rows", None)
            st.error(f"Scan failed: {e}")
        else:
            by_idstring = {a["id_string"]: a for a in kobo_assets if a["id_string"]}
            rows = []
            for f in scto_forms:
                match = by_idstring.get(f["formID"])
                rows.append({
                    "form_id": f["formID"],
                    "on_kobo": bool(match),
                    "kobo_uid": match["uid"] if match else None,
                })
            st.session_state["scan_rows"] = rows
            st.success(f"Found {len(rows)} form(s).")

rows = st.session_state.get("scan_rows")
if rows:
    st.dataframe(
        [
            {
                "SurveyCTO form ID": r["form_id"],
                "Already on Kobo?": "✅ yes" if r["on_kobo"] else "— no",
                "Kobo asset UID": r["kobo_uid"] or "",
            }
            for r in rows
        ],
        use_container_width=True,
        hide_index=True,
    )

    # Step 2 — select
    st.header("2. Choose forms to transfer")
    all_ids = [r["form_id"] for r in rows]
    selected = st.multiselect(
        "Forms", options=all_ids, default=all_ids,
        help="Forms already on Kobo are reused for data only unless you tick "
             "'re-deploy' below.",
    )
    redeploy = st.checkbox(
        "Re-deploy the form even if it already exists on Kobo",
        value=False,
        help="Off (recommended): existing Kobo forms are reused and only new "
             "submissions are pushed. On: the form definition is re-imported "
             "and deployed again, creating a fresh Kobo asset.",
    )

    # Step 3 — migrate
    st.header("3. Transfer")
    st.caption(
        "For each selected form this deploys the form to Kobo if needed, then "
        "pulls every submission (with attachments) and pushes it across. "
        "Re-running is safe — already-transferred submissions are skipped."
    )
    if st.button("🚀 Start transfer", type="primary", disabled=not selected):
        cfg = build_cfg_from_inputs()
        by_id = {r["form_id"]: r for r in rows}

        # Only forms that need a fresh deploy require the console session; open
        # it once, up front, and only if actually needed.
        needs_deploy = any(
            redeploy or not by_id[fid]["on_kobo"] for fid in selected
        )
        session = csrf_token = None
        if needs_deploy:
            with st.spinner("Logging into the SurveyCTO console (needed to fetch form definitions)…"):
                try:
                    session, csrf_token = core.scto_console_login(cfg)
                except Exception as e:  # noqa: BLE001
                    st.warning(
                        f"Could not open a SurveyCTO console session: {e}\n\n"
                        "Forms that are already on Kobo will still transfer their "
                        "data; forms needing a fresh deploy will be skipped."
                    )

        progress = st.progress(0.0)
        summary = []
        for i, form_id in enumerate(selected, start=1):
            st.subheader(f"{form_id}")
            existing_uid = by_id[form_id]["kobo_uid"]
            try:
                with st.spinner(f"Transferring {form_id}…"):
                    log = migrate_one(cfg, form_id, existing_uid, redeploy, session, csrf_token)
                st.code(log or "(no output)", language="text")
                summary.append((form_id, "✅ done"))
            except Exception as e:  # noqa: BLE001
                st.error(f"{form_id} failed: {e}")
                summary.append((form_id, f"❌ {e}"))
            progress.progress(i / len(selected))

        st.header("Summary")
        st.table(
            [{"Form": fid, "Result": status} for fid, status in summary]
        )
        st.balloons()

with st.expander("ℹ️ Notes & caveats"):
    st.markdown(
        """
- **Nothing is stored.** Credentials live only in this browser session and are
  never written to disk by this app.
- **Encrypted SurveyCTO forms** can't be migrated (the data comes back
  encrypted). See the README.
- Some **SurveyCTO-only field types and formulas** are dropped from the form
  definition during migration (their raw data still travels in the submission
  XML). Full list is in the README's *Caveats* section.
- Automatically deploying a form that isn't on Kobo yet relies on an
  **undocumented SurveyCTO console endpoint**. If SurveyCTO changes it, deploy
  the form manually from the SurveyCTO console and use the command-line `form`
  command instead.
- `_submission_time` on Kobo will show the migration date; the original
  submission dates are preserved inside the data fields themselves.
        """
    )
