import io
import typing
from pathlib import Path

import altair as altair
import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from PIL import Image


def format_compact(n: float) -> str:
    """Return compact string for large numbers (e.g., 1.2K, 3.4M, 2.5B)."""
    try:
        n = float(n)
    except Exception:
        return str(n)
    abs_n = abs(n)
    if abs_n >= 1_000_000_000:
        return f"{n/1_000_000_000:.2f}B"
    if abs_n >= 1_000_000:
        return f"{n/1_000_000:.2f}M"
    if abs_n >= 1_000:
        return f"{n/1_000:.1f}K"
    return f"{n:.0f}"


# ----------------------------
# Load Dataset
# ----------------------------
@st.cache_data
def load_data():
    downloads = Path.home() / "Downloads"
    # prefer project folder first, then check Downloads
    path_venuedata = Path("tag_venue_space_data_with_price.csv")
    if not path_venuedata.exists():
        path_venuedata = downloads / "tag_venue_space_data_with_price.csv"
    if not path_venuedata.exists():
        st.error(f"Venue dataset not found: {path_venuedata}")
        return pd.DataFrame(), pd.DataFrame()

    df = pd.read_csv(path_venuedata.as_posix(), encoding='utf-8', engine='python', on_bad_lines='skip')
    df['Price'] = pd.to_numeric(df.get('Price', 0), errors='coerce').fillna(0)
    if 'catering_offered' in df.columns:
        df['catering_offered'] = df['catering_offered'].astype(str).str.replace("‚Äô", "'", regex=False)

    path_social = Path("Instagram_Analytics.csv")
    # if not in project folder, check Downloads
    if not path_social.exists():
        path_social = downloads / "Instagram_Analytics.csv"

    df_social = pd.DataFrame()
    if path_social.exists():
        df_social = pd.read_csv(path_social.as_posix(), encoding='utf-8', engine='python', on_bad_lines='skip', dtype=str)
        df_social.columns = [c.strip() for c in df_social.columns]

        col_map = {}
        for c in df_social.columns:
            lc = c.lower().replace(" ", "_")
            if lc in ("post_id",):
                col_map[c] = "Post_ID"
            elif lc in ("upload_date", "date", "upload_date_time"):
                col_map[c] = "Upload_Date"
            elif lc in ("media_type",):
                col_map[c] = "Media_Type"
            elif lc == "likes":
                col_map[c] = "Likes"
            elif lc == "comments":
                col_map[c] = "Comments"
            elif lc == "shares":
                col_map[c] = "Shares"
            elif lc == "saves":
                col_map[c] = "Saves"
            elif lc == "reach":
                col_map[c] = "Reach"
            elif lc == "impressions":
                col_map[c] = "Impressions"
            elif lc in ("caption_length","caption_length_chars"):
                col_map[c] = "Caption_Length"
            elif lc in ("hashtags_count","hashtags"):
                col_map[c] = "Hashtags_Count"
            elif lc in ("followers_gained","followers"):
                col_map[c] = "Followers_Gained"
            elif lc in ("traffic_source",):
                col_map[c] = "Traffic_Source"
            elif lc in ("engagement_rate",):
                col_map[c] = "Engagement_Rate"
            elif lc in ("content_category",):
                col_map[c] = "Content_Category"
        if col_map:
            df_social.rename(columns=col_map, inplace=True)

        num_cols = ['Likes', 'Comments', 'Shares', 'Saves', 'Reach', 'Impressions',
                    'Caption_Length', 'Hashtags_Count', 'Followers_Gained', 'Engagement_Rate']
        for col in num_cols:
            if col in df_social.columns:
                df_social[col] = pd.to_numeric(df_social[col], errors='coerce').fillna(0)

        if 'Upload_Date' in df_social.columns:
            df_social['Upload_Date'] = pd.to_datetime(df_social['Upload_Date'], errors='coerce', utc=False)
            if df_social['Upload_Date'].isna().mean() > 0.2:
                mask = df_social['Upload_Date'].isna()
                s = df_social.loc[mask, 'Upload_Date'].astype(str)
                hours = s.str.extract(r'(\d{1,2})(?=:)').astype(float).fillna(-1)[0]
                hours_valid = hours.ge(0)
                if hours_valid.any():
                    today = pd.Timestamp.today().normalize()
                    df_social.loc[mask & hours_valid, 'Upload_Date'] = today + pd.to_timedelta(hours[hours_valid].astype(int), unit='h')

        for cat in ('Media_Type', 'Traffic_Source', 'Content_Category'):
            if cat in df_social.columns:
                df_social[cat] = df_social[cat].astype('category')

        if 'Upload_Date' in df_social.columns and df_social['Upload_Date'].notna().any():
            df_social['hour'] = df_social['Upload_Date'].dt.hour.astype('Int64')
            df_social['weekday'] = df_social['Upload_Date'].dt.day_name().astype('category')

    else:
        st.info("Social media dataset not found. Place 'Instagram_Analytics.csv' in Downloads or project folder to enable analytics.")

    return df, df_social

df, df_social = load_data()

# ----------------------------
# Logo and Title
# ---------------------------- 
logo = Image.open("logo.png")
st.image(logo, width=500)
st.markdown("## Moments to Remember, Beautifully Planned")

# ----------------------------
# Tabs/Menu
# ----------------------------
venue_tab, social_tab, manager_tab = st.tabs([
    "Venue Recommendations",
    "Social Media Assistant",
    "Customer & Vendor Manager"
])

# ----------------------------
# Venue Recommendations Tab
# ----------------------------
with venue_tab:
    st.header("Venue Recommendations")

    with st.expander("🎯 Filter Your Event", expanded=True):
        budget_min, budget_max = st.slider(
            "Select Budget Range (£)",
            0,
            int(df['Price'].max()),
            (0, int(df['Price'].max()))
        )

        min_capacity = st.slider(
            "Minimum Capacity",
            0,
            int(df['max_seated'].max()),
            50
        )

        catering_filter = st.selectbox(
            "Catering Preference",
            ["Any", "Venue offers catering", "External catering allowed", "No catering"]
        )

    filtered_df = df[
        (df['Price'] >= budget_min) &
        (df['Price'] <= budget_max) &
        ((df['max_seated'] >= min_capacity) | (df['max_standing'] >= min_capacity))
    ]

    if catering_filter == "Venue offers catering":
        filtered_df = filtered_df[filtered_df['catering_offered'] == "Venue offers catering"]
    elif catering_filter == "External catering allowed":
        filtered_df = filtered_df[filtered_df['external_catering_allowed'] == "External catering allowed"]
    elif catering_filter == "No catering":
        filtered_df = filtered_df[filtered_df['catering_offered'] == "Venue does not offer catering"]

    filtered_df = filtered_df.sort_values(by=['Price', 'max_seated'], ascending=[True, False])

    # Ensure a canonical Venue_Name column exists (use common alternatives or create sequential names)
    if 'Venue_Name' not in filtered_df.columns:
        for alt in ('venue_name', 'venue', 'name', 'Venue'):
            if alt in filtered_df.columns:
                filtered_df = filtered_df.rename(columns={alt: 'Venue_Name'})
                break

    if 'Venue_Name' not in filtered_df.columns:
        filtered_df = filtered_df.reset_index(drop=True)
        filtered_df['Venue_Name'] = [f"Venue {i+1}" for i in range(len(filtered_df))]

    # Normalize/format venue names for display (strip, collapse spaces, Title Case)
    if 'Venue_Name' in filtered_df.columns:
        filtered_df['Venue_Name'] = (
            filtered_df['Venue_Name'].astype(str)
            .str.strip()
            .str.replace(r'\s+', ' ', regex=True)
            .str.title()
        )

    if filtered_df.empty:
        st.warning("No venues match your criteria.")
    else:
        st.markdown("### Top venue recommendations")

        # compact table toggle
        show_table = st.checkbox("Show results as table", value=False)

        if show_table:
            st.dataframe(filtered_df.reset_index(drop=True))
        else:
            # show as simple cards/list for readability, using Venue_Name for title
            for i, row in filtered_df.head(10).reset_index(drop=True).iterrows():
                title = row.get('Venue_Name') or f"Venue {i+1}"
                cols = st.columns([3,1,1,1])
                cols[0].markdown(f"**{title}**")
                price_val = row.get('Price', 0) or 0
                cols[1].markdown(f"**Price**\n{format_compact(price_val)}")
                cap = int(row.get('max_seated') or row.get('max_standing') or 0)
                cols[2].markdown(f"**Capacity**\n{cap}")
                cols[3].markdown(f"**Catering**\n{row.get('catering_offered', 'N/A')}")

                with st.expander("Details", expanded=False):
                    display_cols = [c for c in ['Address', 'Location', 'Website', 'Phone', 'Description'] if c in row.index]
                    if display_cols:
                        d = {c: row.get(c) for c in display_cols}
                        st.write(d)
                    else:
                        st.dataframe(pd.DataFrame([row.dropna().to_dict()]).T)

        st.download_button(
            "Download Filtered Venue List (CSV)",
            filtered_df.to_csv(index=False).encode("utf-8"),
            "filtered_venues.csv",
            "text/csv"
        )

# ----------------------------
# Social Media Tab
# ----------------------------
with social_tab:
    st.header("Social Media Analytics")

    if df_social.empty:
        st.info("No social media data available. Place 'Instagram_Analytics.csv' in your Downloads or project folder.")
    else:
        # Filters
        col1, col2, col3 = st.columns([3,2,2])
        with col1:
            if 'Upload_Date' in df_social.columns and not df_social['Upload_Date'].dropna().empty:
                min_date = pd.to_datetime(df_social['Upload_Date'].min()).date()
                max_date = pd.to_datetime(df_social['Upload_Date'].max()).date()
                date_range = st.date_input("Date range", value=(min_date, max_date))
            else:
                today = pd.Timestamp.today().date()
                date_range = st.date_input("Date range", value=(today, today))
        with col2:
            if 'Media_Type' in df_social.columns and not df_social['Media_Type'].dropna().empty:
                media_options = ["All"] + sorted(df_social['Media_Type'].dropna().unique().tolist())
                media_filter = st.selectbox("Media Type", media_options)
            else:
                media_options = ["All"]
                media_filter = "All"
        with col3:
            if 'Traffic_Source' in df_social.columns and not df_social['Traffic_Source'].dropna().empty:
                src_options = ["All"] + sorted(df_social['Traffic_Source'].dropna().unique().tolist())
                src_filter = st.selectbox("Traffic Source", src_options)
            else:
                src_filter = "All"

        df_a = df_social.copy()
        if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
            start, end = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
        else:
            start = end = pd.to_datetime(date_range)
        if 'Upload_Date' in df_a.columns:
            df_a = df_a[(df_a['Upload_Date'] >= start) & (df_a['Upload_Date'] <= end)]
        if media_filter != "All" and 'Media_Type' in df_a.columns:
            df_a = df_a[df_a['Media_Type'] == media_filter]
        if src_filter != "All" and 'Traffic_Source' in df_a.columns:
            df_a = df_a[df_a['Traffic_Source'] == src_filter]

        metric_label = "Engagement Rate"
        metric = "Engagement_Rate"

        # Basic KPIs
        total_posts = len(df_a)
        avg_eng = df_a['Engagement_Rate'].mean() if 'Engagement_Rate' in df_a.columns else 0
        total_likes = int(df_a['Likes'].sum()) if 'Likes' in df_a.columns else 0
        total_reach = int(df_a['Reach'].sum()) if 'Reach' in df_a.columns else 0

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Posts", f"{total_posts}")
        k2.metric("Avg Engagement Rate", f"{avg_eng:.2f}%")

        compact_likes = format_compact(total_likes)
        compact_reach = format_compact(total_reach)
        k3.metric("Total Likes", compact_likes)
        k3.caption(f"Exact: {total_likes:,}")
        k4.metric("Total Reach", compact_reach)
        k4.caption(f"Exact: {total_reach:,}")

        st.markdown("---")

        # --- Time series (weekly) ---
        if 'Upload_Date' in df_a.columns and not df_a.empty:
            ts = df_a.set_index('Upload_Date').resample('W').agg({'Post_ID':'count', metric:'mean'}).rename(columns={'Post_ID':'Posts', metric:f'Avg_{metric}'})
            if not ts.empty:
                chart_df = ts.reset_index().rename(columns={metric:f'Avg_{metric}'})
                line = altair.Chart(chart_df).transform_fold(
                    [col for col in chart_df.columns if col.startswith('Avg_')]+['Posts'],
                    as_=['series','value']
                ).mark_line(point=True).encode(
                    x='Upload_Date:T',
                    y='value:Q',
                    color='series:N',
                    tooltip=['Upload_Date:T','value:Q']
                ).properties(height=220)
                st.subheader("Activity and Avg Metric Over Time (weekly)")
                st.altair_chart(line, use_container_width=True)

        # --- Heatmap: weekday x hour ---
        if 'hour' in df_a.columns and 'weekday' in df_a.columns and metric in df_a.columns and not df_a.empty:
            weekday_order = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
            heat = df_a.groupby(['weekday','hour'])[metric].mean().reset_index()
            heat['weekday'] = pd.Categorical(heat['weekday'], categories=weekday_order, ordered=True)
            heat = heat.sort_values(['weekday','hour'])
            st.subheader("When to Post — Heatmap (avg metric)")
            heat_chart = altair.Chart(heat).mark_rect().encode(
                x=altair.X('hour:O', title='Hour of day'),
                y=altair.Y('weekday:N', sort=weekday_order, title='Weekday'),
                color=altair.Color(f'{metric}:Q', scale=altair.Scale(scheme='magma'), title=f'Avg {metric_label}'),
                tooltip=['weekday','hour', altair.Tooltip(f'{metric}:Q', format='.2f')]
            ).properties(height=320)
            st.altair_chart(heat_chart, use_container_width=True)

            # show best hour/day overall + per-media quick table
            best_overall = heat.loc[heat[metric].idxmax()]
            st.markdown(f"**Overall best:** {best_overall['weekday']} at {int(best_overall['hour'])}:00 (avg {metric_label}: {best_overall[metric]:.2f})")

            if 'Media_Type' in df_social.columns:
                # per-media best time: compute safely and handle missing/NaN idx values
                if metric in df_a.columns:
                    per_media = df_a.groupby(['Media_Type','weekday','hour'])[metric].mean().reset_index()
                    if not per_media.empty:
                        idx = per_media.groupby('Media_Type')[metric].idxmax()
                        # drop NaNs and ensure integer indexer
                        idx = idx.dropna().astype(int)
                        if not idx.empty:
                            cols_needed = [c for c in ['Media_Type','weekday','hour',metric] if c in per_media.columns]
                            best_per_media = per_media.loc[idx, cols_needed].rename(columns={metric:f'Avg_{metric_label}'})
                            st.subheader("Best time per Media Type")
                            st.dataframe(best_per_media.reset_index(drop=True))
                        else:
                            st.info("No per-media best-time data available after filtering.")
                    else:
                        st.info("No per-media aggregate data available.")
                else:
                    st.info("Metric not available for per-media analysis.")

        else:
            st.info("Insufficient hour/weekday/metric data to build timing heatmap. Ensure 'Upload_Date' and chosen metric exist.")

        # --- Media type comparison ---
        if 'Media_Type' in df_a.columns and metric in df_a.columns and not df_a.empty:
            media_perf = df_a.groupby('Media_Type').agg(
                Avg_Value=(metric,'mean'),
                Posts=('Post_ID','count')
            ).reset_index().sort_values('Avg_Value', ascending=False)
            st.subheader(f"Media Type Performance — Avg {metric_label}")
            bar = altair.Chart(media_perf).mark_bar().encode(
                x=altair.X('Avg_Value:Q', title=f'Avg {metric_label}'),
                y=altair.Y('Media_Type:N', sort='-x', title='Media Type'),
                color=altair.Color('Media_Type:N', legend=None),
                tooltip=['Media_Type','Avg_Value','Posts']
            ).properties(height=200)
            st.altair_chart(bar, use_container_width=True)
        else:
            st.info("No Media_Type or metric data to compare media types.")

        # --- Caption length vs engagement scatter ---
        if 'Caption_Length' in df_a.columns and metric in df_a.columns and not df_a.empty:
            st.subheader("Caption Length vs Metric (scatter)")
            sc = altair.Chart(df_a).mark_circle(size=60).encode(
                x=altair.X('Caption_Length:Q', title='Caption length (chars)'),
                y=altair.Y(f'{metric}:Q', title=metric_label),
                color=altair.Color('Media_Type:N', legend=altair.Legend(title="Media Type")) if 'Media_Type' in df_a.columns else altair.value('steelblue'),
                tooltip=['Post_ID','Upload_Date', 'Media_Type', altair.Tooltip(f'{metric}:Q', format='.2f')]
            ).interactive().properties(height=300)
            try:
                trend = sc.transform_loess('Caption_Length', metric).mark_line(color='black')
                st.altair_chart(sc + trend, use_container_width=True)
            except Exception:
                st.altair_chart(sc, use_container_width=True)

        # --- Top posts table ---
        if metric in df_a.columns and not df_a.empty:
            st.subheader(f"Top posts by {metric_label}")
            top = df_a.nlargest(10, metric)
            cols_show = [c for c in ['Post_ID','Upload_Date','Media_Type',metric,'Likes','Comments','Saves','Followers_Gained','Traffic_Source'] if c in top.columns]
            st.dataframe(top[cols_show].reset_index(drop=True))
            buf2 = io.BytesIO()
            top[cols_show].to_csv(buf2, index=False)
            buf2.seek(0)
        else:
            st.info("No data available for the selected metric.")

        buf = io.BytesIO()
        df_a.to_csv(buf, index=False)
        buf.seek(0)
        st.download_button("Download filtered social data (CSV)", buf, "social_filtered.csv", "text/csv")

# ----------------------------
# Customer & Vendor Manager Tab
# ----------------------------
def save_to_excel(data, file_path="customer_vendor_data.xlsx"):
    try:
        wb = load_workbook(file_path)
        ws = wb.active
    except FileNotFoundError:
        wb = Workbook()
        ws = wb.active
        ws.append(["Name", "Contact", "Budget", "Event Theme", "Vendor Type", "Notes"])

    ws.append(data)
    wb.save(file_path)
    wb.close()

with manager_tab:
    st.header("Customer & Vendor Management")

    # Initialize default values in session_state
    defaults = {
        "name": "",
        "contact": "",
        "budget": 0,
        "event_theme": "",
        "vendor_type": "Customer",
        "notes": ""
    }

    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

    # Clear Form button (original wording)
    if st.button("📝 Click here to input new data"):
        for key, value in defaults.items():
            st.session_state[key] = value
        st.rerun()  # ensures form refresh

    # Input fields
    with st.form("customer_form"):
        name = st.text_input("Name", key="name")
        contact = st.text_input("Contact Number / Email", key="contact")
        budget = st.number_input("Budget (RM)", min_value=0, key="budget")
        event_theme = st.text_input("Event Theme (optional)", key="event_theme")
        vendor_type = st.selectbox(
            "Vendor Type",
            ["Customer", "Canopy Vendor", "Catering Vendor", "Decoration Vendor", "Other Vendor"],
            key="vendor_type"
        )
        notes = st.text_area("Notes (optional)", key="notes")

        submitted = st.form_submit_button("💾 Save Record")

    if submitted:
        if st.session_state.name.strip() != "" and st.session_state.contact.strip() != "":
            save_to_excel([
                st.session_state.name,
                st.session_state.contact,
                st.session_state.budget,
                st.session_state.event_theme,
                st.session_state.vendor_type,
                st.session_state.notes
            ])
            st.success("Record successfully saved to Excel!")
        else:
            st.error("Name and Contact are required.")

    # ----------------------------
    # Search + Filter Records
    # ----------------------------
    try:
        df_records = pd.read_excel("customer_vendor_data.xlsx")
        st.subheader("📄 Saved Records")

        # Search inputs
        s1, s2, s3, s4 = st.columns(4)
        with s1:
            name_search = st.text_input("Search Name", key="search_name")
        with s2:
            contact_search = st.text_input("Search Contact", key="search_contact")
        with s3:
            theme_search = st.text_input("Search Event Theme", key="search_theme")
        with s4:
            notes_search = st.text_input("Search Notes", key="search_notes")

        # Vendor filter with Select All
        vendor_options = ["Select All"] + sorted(df_records["Vendor Type"].unique().tolist())
        selected_vendors = st.multiselect(
            "Filter Vendor Type",
            vendor_options,
            default=["Select All"],
            key="vendor_filter"
        )

        if "Select All" in selected_vendors:
            vendor_filter = df_records["Vendor Type"].unique()
        else:
            vendor_filter = selected_vendors

        # Apply filters
        filtered = df_records[
            df_records["Vendor Type"].isin(vendor_filter) &
            df_records["Name"].str.contains(name_search, case=False, na=False) &
            df_records["Contact"].str.contains(contact_search, case=False, na=False) &
            df_records["Event Theme"].str.contains(theme_search, case=False, na=False) &
            df_records["Notes"].str.contains(notes_search, case=False, na=False)
        ]

        st.dataframe(filtered)

        # Download filtered data
        buffer = io.BytesIO()
        filtered.to_excel(buffer, index=False, engine="openpyxl")
        buffer.seek(0)

        st.download_button(
            "⬇️ Download Filtered Records",
            buffer,
            "filtered_customer_vendor_data.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except FileNotFoundError:
        st.info("No records found yet.")
