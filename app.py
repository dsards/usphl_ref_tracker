from datetime import datetime
import hmac
import os
import pandas as pd
import streamlit as st
import usphl_ref_stats

st.set_page_config(page_title="USPHL Premier & NCDC Officials Tracker", layout="wide")


def check_optional_password() -> bool:
    """Enforce a password prompt if APP_PASSWORD is set in Streamlit Secrets."""
    try:
        expected = st.secrets.get("APP_PASSWORD")
    except Exception:
        expected = None

    if not expected:
        return True

    if st.session_state.get("authenticated"):
        return True

    st.title("USPHL Officials Tracker Login")
    with st.form("login_form"):
        entered = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign In")

    if submitted:
        if hmac.compare_digest(entered, str(expected)):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect password.")

    return False


if not check_optional_password():
    st.stop()

st.title("2026–27 USPHL Premier & NCDC Officials Tracker")
st.caption("Tracks Referees, Linesmen, infraction breakdowns, team splits, and Home vs. Away differentials.")

# Sidebar configuration
with st.sidebar:
    st.header("Scan Settings")
    scan_mode = st.radio(
        "How should the app find games?",
        ["Game ID Range (Auto-Stop)", "TimeToScore Schedule URLs"],
        index=0,
    )

    custom_template = st.text_input(
        "Gamesheet URL Template",
        value=usphl_ref_stats.DEFAULT_GAMESHEET_TEMPLATES[0],
        help="Use {game_id} where the game number belongs. Copy any live USPHL gamesheet link and replace the number with {game_id}.",
    )

    include_premier = st.checkbox("Include USPHL Premier", value=True)
    include_ncdc = st.checkbox("Include NCDC", value=True)

    league_jobs = []
    if scan_mode == "Game ID Range (Auto-Stop)":
        if include_premier:
            st.subheader("USPHL Premier")
            p_start = st.number_input("Premier Start Game ID", min_value=1, value=1, step=1)
            p_end = st.number_input("Premier Max Game ID", min_value=1, value=2500, step=100)
            league_jobs.append({"league": "USPHL Premier", "start_id": int(p_start), "end_id": int(p_end)})
        if include_ncdc:
            st.subheader("NCDC")
            n_start = st.number_input("NCDC Start Game ID", min_value=1, value=1, step=1)
            n_end = st.number_input("NCDC Max Game ID", min_value=1, value=1500, step=100)
            league_jobs.append({"league": "NCDC", "start_id": int(n_start), "end_id": int(n_end)})

        stop_after = st.number_input("Auto-stop after N unplayed games", min_value=5, max_value=100, value=20)
    else:
        stop_after = 20
        if include_premier:
            p_sched = st.text_input(
                "Premier Schedule URL",
                placeholder="https://stats.usphl.timetoscore.com/display-schedule.php?...",
            )
            if p_sched.strip():
                league_jobs.append({"league": "USPHL Premier", "schedule_url": p_sched.strip()})
        if include_ncdc:
            n_sched = st.text_input(
                "NCDC Schedule URL",
                placeholder="https://stats.usphl.timetoscore.com/display-schedule.php?...",
            )
            if n_sched.strip():
                league_jobs.append({"league": "NCDC", "schedule_url": n_sched.strip()})

# Quick 1-click gamesheet verification tool
with st.expander("Step 1: Test One Live USPHL Gamesheet URL First", expanded=not os.path.exists(usphl_ref_stats.OUTPUT_XLSX)):
    st.write(
        "Open any completed game on `usphl.com/premier/game-center/schedules/` or "
        "`usphl.com/ncdc/game-center/schedules/`, copy its gamesheet link, and paste it below to verify officials and penalties parse cleanly."
    )
    test_url = st.text_input("Paste one completed USPHL gamesheet URL", placeholder="https://...")
    if st.button("Test Gamesheet URL"):
        if not test_url.strip():
            st.warning("Paste a full gamesheet URL first.")
        else:
            try:
                result = usphl_ref_stats.test_single_gamesheet(test_url.strip())
                st.write(f"**HTTP Status:** {result['status_code']}")
                if result["parsed"]:
                    p = result["parsed"]
                    st.success(
                        f"Parsed **{p['away_team']} at {p['home_team']}** ({p['date']}) — "
                        f"Referees: `{p['referees']}` | Linesmen: `{p['linesmen']}` | "
                        f"Penalties found: **{len(p['penalties'])}**"
                    )
                    if p["penalties"]:
                        st.dataframe(pd.DataFrame(p["penalties"]), use_container_width=True, hide_index=True)
                else:
                    st.error("Connected to the page, but could not detect officials or penalties yet. Copy the preview text below and share it to fine-tune the parser.")
                    st.code(result["text_preview"])
            except Exception as exc:
                st.error(f"Could not fetch URL: {exc}")

st.divider()

xlsx_path = usphl_ref_stats.OUTPUT_XLSX
col1, col2 = st.columns([1, 2])

with col1:
    if st.button("Refresh USPHL Data", type="primary", use_container_width=True):
        if not league_jobs:
            st.warning("Configure at least one league in the left sidebar first.")
        else:
            progress_bar = st.progress(0.0)
            status_text = st.empty()

            def update_progress(msg: str, frac: float):
                status_text.text(msg)
                progress_bar.progress(min(max(frac, 0.0), 1.0))

            templates = [custom_template.strip()] + [
                t for t in usphl_ref_stats.DEFAULT_GAMESHEET_TEMPLATES if t != custom_template.strip()
            ]
            scan_res = usphl_ref_stats.run_scan(
                league_jobs=league_jobs,
                gamesheet_templates=templates,
                max_consecutive_unplayed=int(stop_after),
                output_path=xlsx_path,
                progress_cb=update_progress,
            )

            for note in scan_res["notes"]:
                st.info(note)

            if scan_res["parsed_count"] > 0:
                st.success(f"Done! Parsed {scan_res['parsed_count']} completed gamesheets.")
            else:
                st.error("No completed gamesheets were parsed. Use the 'Test One Live USPHL Gamesheet URL First' box above to verify the URL pattern and starting Game ID.")

if not os.path.exists(xlsx_path):
    st.info("No workbook generated yet. Test one live gamesheet URL above, set your Game IDs or Schedule URLs in the sidebar, and click **Refresh USPHL Data**.")
    st.stop()

updated_ts = datetime.fromtimestamp(os.path.getmtime(xlsx_path)).strftime("%b %d, %Y %I:%M %p")
with col2:
    with open(xlsx_path, "rb") as f:
        st.download_button(
            label=f"Download 7-Tab Excel Workbook (updated {updated_ts})",
            data=f.read(),
            file_name=xlsx_path,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

league_filter = st.radio("Filter Dashboard by League", ["All", "USPHL Premier", "NCDC"], horizontal=True)

sheet_names = [
    "Referee Summary",
    "Linesman Summary",
    "Infraction Breakdown",
    "Team Splits",
    "Home vs Away Splits",
    "Game Crews",
    "Penalty Log",
]
tabs = st.tabs(sheet_names)

for tab, sheet in zip(tabs, sheet_names):
    with tab:
        df = pd.read_excel(xlsx_path, sheet_name=sheet, engine="openpyxl")
        if league_filter != "All" and "League" in df.columns:
            df = df[df["League"] == league_filter]
        if sheet == "Referee Summary" and not df.empty:
            chart_df = df.head(25).set_index("Referee")["Penalties / Game"]
            st.bar_chart(chart_df)
        st.dataframe(df, use_container_width=True, hide_index=True)