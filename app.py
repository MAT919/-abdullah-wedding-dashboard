"""Abdullah's Wedding — Guest Management Dashboard (Streamlit + Excel / HF Dataset)."""

from __future__ import annotations

import pandas as pd
import plotly.express as px
import streamlit as st

import db
from pdf_export import generate_full_report_pdf, generate_summary_pdf

st.set_page_config(
    page_title="Abdullah's Wedding — Guest Manager",
    page_icon="💌",
    layout="wide",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: #f8f9fb;
        border: 1px solid #e6e9ef;
        border-radius: 10px;
        padding: 12px 16px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Ensure Excel DB exists (pull from HF Dataset once on fresh session startup if configured)
if "db_initialized" not in st.session_state:
    db.ensure_db_ready(pull_remote=True)
    st.session_state["db_initialized"] = True
else:
    db.ensure_db_ready(pull_remote=False)

locations = db.get_locations()
functions = db.get_functions()
df = db.load_guests_df()
hf_connected, sync_msg = db.get_sync_status()

# ---------------------------------------------------------------------------
# Sidebar — Excel Database, HF Dataset Sync, Locations/Functions & Backup
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("📊 Excel Database")
    if hf_connected:
        st.success(
            f"☁️ {sync_msg}\n\n"
            f"Locations: **{len(locations)}** | Functions: **{len(functions)}** | Guests: **{len(df)}**"
        )
        if st.button("🔄 Pull Latest from HF Dataset", use_container_width=True):
            ok, msg = db.pull_from_hf()
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.warning(msg)
    else:
        st.info(
            f"💾 {sync_msg}\n\n"
            f"Locations: **{len(locations)}** | Functions: **{len(functions)}** | Guests: **{len(df)}**"
        )

    with st.expander("➕ Add Location or Function"):
        new_loc_input = st.text_input("New Location", placeholder="e.g., Civil Lines")
        if st.button("Add Location", use_container_width=True):
            if new_loc_input.strip():
                db.add_location(new_loc_input.strip())
                st.success(f"Added location: {new_loc_input.strip()}")
                st.rerun()

        st.divider()
        new_fn_input = st.text_input("New Function", placeholder="e.g., Nikah / Sangeet")
        if st.button("Add Function", use_container_width=True):
            if new_fn_input.strip():
                db.add_function(new_fn_input.strip())
                st.success(f"Added function: {new_fn_input.strip()}")
                st.rerun()

    st.divider()
    st.subheader("💾 Excel Backup & Restore")
    if db.EXCEL_PATH.exists():
        st.download_button(
            "⬇️ Download Excel (wedding_guests.xlsx)",
            data=db.EXCEL_PATH.read_bytes(),
            file_name="wedding_guests.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    uploaded_xlsx = st.file_uploader("Upload / Restore Excel (.xlsx)", type=["xlsx"])
    if uploaded_xlsx is not None:
        if st.button("⬆️ Restore from Excel", use_container_width=True):
            err = db.restore_excel_bytes(uploaded_xlsx.getvalue())
            if err:
                st.error(err)
            else:
                st.success("Excel database restored successfully!")
                st.rerun()

    st.divider()
    st.caption(
        f"Total Cards to Prepare: **{int(df['Cards'].sum()) if not df.empty else 0}**"
    )

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
st.title("💌 Abdullah's Wedding — Guest Management")
st.caption(
    "Add or remove guests per function, manage invitation cards, and view live totals by location and function."
)

tab_manage, tab_summary = st.tabs(["👥 Guest Management", "📊 Summary & Analytics"])

# ===========================================================================
# TAB 1: GUEST MANAGEMENT
# ===========================================================================
with tab_manage:
    # --- 1. Add New Guest ---
    with st.expander("➕ Add New Guest", expanded=False):
        with st.form("add_guest_form", clear_on_submit=True):
            c1, c2 = st.columns([2, 2])
            new_name = c1.text_input("Guest / Family Name *", placeholder="e.g., Haji Ahmad Bhai")
            loc_choice = c2.selectbox("Location *", locations + ["+ Add New Location"])
            custom_loc = ""
            if loc_choice == "+ Add New Location":
                custom_loc = st.text_input("New Location Name *", placeholder="e.g., Aligarh University")

            fn_cols = st.columns(len(functions) + 1)
            new_fn_counts = {}
            for idx, fn in enumerate(functions):
                default_val = 1 if idx == 0 else 0
                new_fn_counts[fn] = fn_cols[idx].number_input(
                    f"{fn} People", min_value=0, max_value=100, value=default_val, step=1
                )
            new_cards = fn_cols[-1].number_input("Cards Needed", min_value=0, max_value=20, value=1, step=1)
            new_remark = st.text_input("Remark (optional)", value="C")

            if st.form_submit_button("Add Guest", type="primary"):
                final_loc = custom_loc.strip() if loc_choice == "+ Add New Location" else loc_choice
                if not new_name.strip():
                    st.error("Please enter a guest name.")
                elif not final_loc:
                    st.error("Please enter a location name.")
                else:
                    db.add_guest(
                        name=new_name.strip(),
                        location=final_loc,
                        function_counts=new_fn_counts,
                        cards=int(new_cards),
                        remark=new_remark.strip(),
                    )
                    st.success(f"Added **{new_name.strip()}** ({final_loc}).")
                    st.rerun()

    # --- 2. Add / Remove Guest from a Function or Delete Guest ---
    st.subheader("🎯 Add / Remove Guest from Functions")
    if df.empty:
        st.info("No guests found. Use 'Add New Guest' above to add entries.")
    else:
        col_loc_pick, col_guest_pick = st.columns([1.5, 2.5])
        quick_loc = col_loc_pick.selectbox(
            "Filter by Location",
            ["All Locations"] + locations,
            key="quick_loc_filter",
        )
        subset = df if quick_loc == "All Locations" else df[df["Location"] == quick_loc]

        guest_options = {
            f"#{row['ID']} — {row['Name']} ({row['Location']})": int(row["ID"])
            for _, row in subset.iterrows()
        }

        if not guest_options:
            st.warning("No guests found in this location.")
        else:
            selected_label = col_guest_pick.selectbox(
                "Select Guest",
                list(guest_options.keys()),
                key="selected_guest_box",
            )
            selected_id = guest_options[selected_label]
            guest_row = df[df["ID"] == selected_id].iloc[0]

            # One-click remove-from-function buttons + delete guest
            btn_cols = st.columns(len(functions) + 1)
            for idx, fn in enumerate(functions):
                current_cnt = int(guest_row[fn])
                with btn_cols[idx]:
                    if st.button(
                        f"❌ Remove from {fn} ({current_cnt})",
                        disabled=(current_cnt == 0),
                        use_container_width=True,
                        key=f"rm_{selected_id}_{fn}",
                    ):
                        db.set_guest_function_count(selected_id, fn, 0)
                        st.success(f"Removed {guest_row['Name']} from {fn}.")
                        st.rerun()

            with btn_cols[-1]:
                if st.button(
                    "🗑️ Delete Guest",
                    type="secondary",
                    use_container_width=True,
                    key=f"del_{selected_id}",
                ):
                    db.delete_guest(selected_id)
                    st.success(f"Deleted {guest_row['Name']}.")
                    st.rerun()

            # Detailed update form for the selected guest
            with st.form("edit_single_guest"):
                e_cols = st.columns([2] + [1] * (len(functions) + 1))
                edit_name = e_cols[0].text_input("Name", value=str(guest_row["Name"]))
                edit_fn_counts = {}
                for idx, fn in enumerate(functions):
                    edit_fn_counts[fn] = e_cols[idx + 1].number_input(
                        fn, min_value=0, max_value=100, value=int(guest_row[fn]), step=1
                    )
                edit_cards = e_cols[-1].number_input(
                    "Cards", min_value=0, max_value=20, value=int(guest_row["Cards"]), step=1
                )

                ec_loc, ec_rem = st.columns([2, 2])
                loc_idx = locations.index(guest_row["Location"]) if guest_row["Location"] in locations else 0
                edit_loc = ec_loc.selectbox("Location", locations, index=loc_idx)
                edit_remark = ec_rem.text_input("Remark", value=str(guest_row["Remark"]))

                if st.form_submit_button("💾 Save Guest Changes", type="primary"):
                    db.update_guest(
                        guest_id=selected_id,
                        name=edit_name.strip(),
                        location=edit_loc,
                        function_counts=edit_fn_counts,
                        cards=int(edit_cards),
                        remark=edit_remark.strip(),
                    )
                    st.success(f"Updated **{edit_name.strip()}**.")
                    st.rerun()

    st.divider()

    # --- 3. Search, Filter & Inline Bulk Editor ---
    st.subheader("📋 Full Guest Directory")
    f1, f2, f3 = st.columns([2, 1.5, 1.5])
    search_text = f1.text_input("Search by guest name", placeholder="Type a name...")
    filter_loc = f2.selectbox("Location", ["All"] + locations, key="table_loc_filter")
    func_filter_options = ["All"] + [f"{fn} (>0)" for fn in functions] + ["Needs Card (>0)"]
    filter_func = f3.selectbox("Function / Card Filter", func_filter_options)

    filtered = df.copy()
    if search_text.strip():
        filtered = filtered[filtered["Name"].str.contains(search_text.strip(), case=False, na=False)]
    if filter_loc != "All":
        filtered = filtered[filtered["Location"] == filter_loc]
    if filter_func == "Needs Card (>0)":
        filtered = filtered[filtered["Cards"] > 0]
    elif filter_func != "All":
        fn_name = filter_func.replace(" (>0)", "")
        if fn_name in filtered.columns:
            filtered = filtered[filtered[fn_name] > 0]

    fn_caption = " | ".join(f"{fn}: **{int(filtered[fn].sum())}**" for fn in functions)
    st.caption(
        f"Showing **{len(filtered)}** of **{len(df)}** entries | {fn_caption} | "
        f"Cards: **{int(filtered['Cards'].sum())}**"
    )

    col_config = {
        "ID": st.column_config.NumberColumn("ID", width="small"),
        "Location": st.column_config.SelectboxColumn("Location", options=locations, width="medium"),
        "Name": st.column_config.TextColumn("Guest Name", width="medium"),
        "Cards": st.column_config.NumberColumn("Cards", min_value=0, max_value=20, step=1),
        "Remark": st.column_config.TextColumn("Remark", width="small"),
    }
    for fn in functions:
        col_config[fn] = st.column_config.NumberColumn(fn, min_value=0, max_value=100, step=1)

    edited_view = st.data_editor(
        filtered,
        use_container_width=True,
        hide_index=True,
        disabled=["ID"],
        column_config=col_config,
        key="bulk_editor",
    )

    if st.button("💾 Save Table Edits", type="primary"):
        ok, msg = db.bulk_update_from_df(edited_view)
        if ok:
            st.success(f"All table edits saved! {msg}")
            st.rerun()
        else:
            st.warning(msg)


# ===========================================================================
# TAB 2: SUMMARY & ANALYTICS
# ===========================================================================
with tab_summary:
    if df.empty:
        st.info("No guest data available yet.")
    else:
        total_entries = len(df)
        total_cards = int(df["Cards"].sum())

        # --- Top KPI Row ---
        kpi_cols = st.columns(len(functions) + 2)
        kpi_cols[0].metric("Guest Entries", f"{total_entries:,}")
        for idx, fn in enumerate(functions):
            kpi_cols[idx + 1].metric(f"{fn} People", f"{int(df[fn].sum()):,}")
        kpi_cols[-1].metric("Cards to Prepare", f"{total_cards:,}")

        st.divider()

        # --- Summary by Location ---
        st.subheader("📍 Total People & Cards by Location")
        loc_summary = db.get_location_summary_df()

        grand_total = {"Location": "GRAND TOTAL", "Entries": int(loc_summary["Entries"].sum())}
        for fn in functions:
            grand_total[fn] = int(loc_summary[fn].sum())
        grand_total["Cards Needed"] = int(loc_summary["Cards Needed"].sum())

        loc_display = pd.concat([loc_summary, pd.DataFrame([grand_total])], ignore_index=True)
        st.dataframe(loc_display, use_container_width=True, hide_index=True)

        # --- Charts ---
        ch1, ch2 = st.columns([3, 2])
        with ch1:
            melted = loc_summary.melt(
                id_vars="Location",
                value_vars=functions,
                var_name="Function",
                value_name="People",
            )
            fig_loc = px.bar(
                melted,
                x="Location",
                y="People",
                color="Function",
                barmode="group",
                text="People",
                title="People by Location & Function",
                color_discrete_map={
                    "Walima": "#2E86AB",
                    "Mehndi": "#F18F01",
                    "Barat": "#C73E1D",
                },
            )
            fig_loc.update_traces(textposition="outside")
            fig_loc.update_layout(xaxis_title="", yaxis_title="Number of People", legend_title="Function")
            st.plotly_chart(fig_loc, use_container_width=True)

        with ch2:
            fig_cards = px.bar(
                loc_summary.sort_values("Cards Needed", ascending=True),
                x="Cards Needed",
                y="Location",
                orientation="h",
                text="Cards Needed",
                title="Invitation Cards Needed by Location",
                color_discrete_sequence=["#6B4E71"],
            )
            fig_cards.update_traces(textposition="outside")
            fig_cards.update_layout(xaxis_title="Cards", yaxis_title="")
            st.plotly_chart(fig_cards, use_container_width=True)

        # --- Summary by Function ---
        st.subheader("🎉 Summary by Function")
        func_df = db.get_function_summary_df()
        st.dataframe(func_df, use_container_width=True, hide_index=True)

        # --- Exports ---
        st.divider()
        st.subheader("⬇️ Export Reports (PDF & CSV)")

        pdf1, pdf2 = st.columns(2)
        summary_pdf_bytes = generate_summary_pdf(loc_summary, func_df, functions)
        pdf1.download_button(
            "📑 Download Summary PDF (Location & Function Totals)",
            data=summary_pdf_bytes,
            file_name="abdullah_wedding_location_function_summary.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True,
        )

        full_pdf_bytes = generate_full_report_pdf(df, loc_summary, func_df, functions)
        pdf2.download_button(
            "📘 Download Full Guest List PDF (Per Location + Totals)",
            data=full_pdf_bytes,
            file_name="abdullah_wedding_full_report.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

        ex1, ex2, ex3 = st.columns(3)

        ex1.download_button(
            "📄 Download Full Guest List (CSV)",
            data=df.to_csv(index=False).encode("utf-8"),
            file_name="abdullah_wedding_guests.csv",
            mime="text/csv",
            use_container_width=True,
        )

        card_cols = ["Location", "Name", "Cards"] + functions + ["Remark"]
        card_list = df[df["Cards"] > 0][card_cols].sort_values(["Location", "Name"])
        ex2.download_button(
            f"💌 Download Card Print List ({total_cards} cards)",
            data=card_list.to_csv(index=False).encode("utf-8"),
            file_name="abdullah_wedding_cards_list.csv",
            mime="text/csv",
            use_container_width=True,
        )

        ex3.download_button(
            "📊 Download Location Summary (CSV)",
            data=loc_display.to_csv(index=False).encode("utf-8"),
            file_name="abdullah_wedding_location_summary.csv",
            mime="text/csv",
            use_container_width=True,
        )
