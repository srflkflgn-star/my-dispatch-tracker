import streamlit as st
import pandas as pd
import os
import urllib.parse
import requests
import difflib
import math

st.set_page_config(page_title="የዕለት ስምሪት እና ሎጂስቲክስ አስተዳደር", page_icon="🚚", layout="wide")

st.title("🚚 የዕለት ስምሪት እና ሎጂስቲክስ ክትትል ሲስተም")
st.markdown("---")

EXCEL_FILE = "Dispatch_Management_Form.xlsx"

@st.cache_data
def load_data():
    if os.path.exists(EXCEL_FILE):
        try:
            df = pd.read_excel(EXCEL_FILE, engine='openpyxl', header=2)
            if 'Order No / የትዕዛዝ ቁጥር' in df.columns:
                df = df.dropna(subset=['Order No / የትዕዛዝ ቁጥር'])
            return df
        except Exception as e:
            st.error(f"ስህተት ተፈጥሯል: {e}")
            return pd.DataFrame()
    return pd.DataFrame()

df = load_data()

if not df.empty:
    df.columns = df.columns.str.strip()

    # 1. ኪፒአይ ማጠቃለያዎች (KPI Metrics)
    col1, col2, col3, col4 = st.columns(4)
    
    total_orders = len(df)
    company_count = 0
    hired_count = 0
    ownership_col = 'Fleet Ownership / የመኪና ባለቤትነት'
    
    if ownership_col in df.columns:
        company_count = len(df[df[ownership_col].astype(str).str.contains('Company', case=False, na=False)])
        hired_count = len(df[df[ownership_col].astype(str).str.contains('Hired|የኪራይ', case=False, na=False)])

    total_cost = 0.0
    cost_col = 'Freight Cost / የትራንስፖርት ወጪ'
    if cost_col in df.columns:
        total_cost = pd.to_numeric(df[cost_col], errors='coerce').sum()

    col1.metric("ጠቅላላ ትዕዛዞች", f"{total_orders}")
    col2.metric("የድርጅት መኪና", f"{company_count}")
    col3.metric("የኪራይ መኪና", f"{hired_count}")
    col4.metric("ጠቅላላ ወጪ", f"{total_cost:,.2f} ETB")

    st.markdown("---")

    # 2. የዕለት ትዕዛዞች ሰንጠረዥ
    st.markdown("### 📋 የዕለት ትዕዛዞች እና ስምሪት ዝርዝር")
    st.dataframe(df, use_container_width=True)

    # 3. ግራፍ ማሳያ
    st.markdown("### 📊 በአቅጣጫ የተከፋፈለ ጭነት (Weight by Route)")
    route_col = 'Route / አቅጣጫ'
    weight_col = 'Cargo Weight (Kg/Ton)'
    
    if route_col in df.columns and weight_col in df.columns:
        df[weight_col] = pd.to_numeric(df[weight_col], errors='coerce')
        route_summary = df.groupby(route_col)[weight_col].sum()
        st.bar_chart(route_summary)
else:
    st.warning(f"እባክዎ '{EXCEL_FILE}' ፋይል ውስጥ ትክክለኛ መረጃ መኖሩን ይዩ!")

# ==========================================
# የአዲስ አበባ ሰፈሮች እና የአጎራባች ከተሞች ሰፈሮች (ቡራዩ፣ ዱከም፣ ቢሾፍቱ፣ ሆለታ፣ ሱሉልታ፣ ለገጣፎ፣ ሰንዳፋ ወዘተ.) ጂፒኤስ መጋጠሚያዎች
# ==========================================
GPS_LOCATIONS = {
    # --- ንፋስ ስልክ ላፍቶ ክ/ከተማ & ገላን / ቃሊቲ ---
    "AMG Holdings - Gelan": (8.8365, 38.7655),
    "ገላን": (8.8380, 38.7680),
    "ገላን ኮንዶሚኒየም": (8.8445, 38.7715),
    "ቱሉ ዲምቱ": (8.8685, 38.7920),
    "ቃሊቲ": (8.9140, 38.7610),
    "ቃሊቲ ገብርኤል": (8.9185, 38.7580),
    "ጎተራ": (8.9700, 38.7510),
    "ጎተራ (ወንጌላዊት)": (8.9725, 38.7545),
    "ሳሪስ": (8.9470, 38.7600),
    "ሳሪስ አቦ": (8.9535, 38.7655),
    "ካራ ቆሬ": (8.9380, 38.7490),
    "ሀና ማርያም": (8.9310, 38.7530),
    "ሳር ቤት": (8.9975, 38.7405),
    "ካርል አደባባይ": (8.9910, 38.7330),
    "ለቡ": (8.9660, 38.7240),
    "ለቡ መብራት ኃይል": (8.9620, 38.7210),
    "ጀሞ": (8.9520, 38.7180),
    "ጀሞ 1": (8.9450, 38.7150),
    "ጀሞ 2": (8.9560, 38.7130),
    "ጀሞ 3": (8.9610, 38.7100),

    # --- ቂርቆስ ክ/ከተማ ---
    "ጎፋ": (8.9830, 38.7590),
    "ጎፋ ገብርኤል": (8.9800, 38.7610),
    "ቄራ": (8.9875, 38.7555),
    "ላንቻ": (8.9935, 38.7570),
    "ወሎ ሰፈር": (9.0005, 38.7675),
    "ኦሎምፒያ": (9.0035, 38.7700),
    "በቅሎ ቤት": (9.0070, 38.7730),
    "ኡራኤል": (9.0125, 38.7735),
    "እስታዲየም": (9.0135, 38.7595),
    "ለገሃር": (9.0165, 38.7550),
    "ካዛንቺስ": (9.0220, 38.7660),

    # --- ልደታ ክ/ከተማ ---
    "ተክለ ሀይማኖት": (9.0330, 38.7420),
    "ልደታ": (9.0190, 38.7380),
    "ሜክሲኮ": (9.0150, 38.7460),
    "ባልቻ ሆስፒታል": (9.0180, 38.7440),
    "ጥቁር አንበሳ": (9.0245, 38.7545),

    # --- አራዳ ክ/ከተማ ---
    "ፒያሳ": (9.0350, 38.7520),
    "ፒያሳ ጊዮርጊስ": (9.0370, 38.7500),
    "ቸርችል ጎዳና": (9.0310, 38.7530),
    "ቴዎድሮስ አደባባይ": (9.0335, 38.7495),
    "አራዳ": (9.0340, 38.7540),
    "አራት ኪሎ": (9.0310, 38.7630),
    "ስድስት ኪሎ": (9.0430, 38.7620),
    "ቤተ መንግሥት አካባቢ": (9.0320, 38.7580),

    # --- ጉለሌ ክ/ከተማ ---
    "ሽሮ ሜዳ": (9.0540, 38.7480),
    "እንጦጦ": (9.0720, 38.7580),
    "ፈረንሳይ ለጋሲዮን": (9.0580, 38.7650),
    "ቀበና": (9.0350, 38.7770),
    "ጉለሌ / ድል በር": (9.0560, 38.7330),

    # --- አዲስ ከተማ እና ኮልፌ ቀራንዮ ክ/ከተማ ---
    "መርካቶ": (9.0310, 38.7320),
    "አውቶቡስ ተራ": (9.0365, 38.7315),
    "አንዋር መስጊድ": (9.0340, 38.7360),
    "ራጉኤል": (9.0385, 38.7285),
    "ጳውሎስ ሆስፒታል": (9.0465, 38.7265),
    "አዲስ ከተማ": (9.0420, 38.7340),
    "ዊንጌት": (9.0510, 38.7215),
    "አስኮ": (9.0550, 38.7150),
    "ኮልፌ": (9.0420, 38.7120),

    # --- ቦሌ፣ የካ እና ለሚ ኩራ ክ/ከተማ ---
    "ቦሌ": (8.9960, 38.7880),
    "ቦሌ ሚካኤል": (8.9860, 38.7810),
    "ቦሌ መድኃኔዓለም": (9.0020, 38.7850),
    "ቦሌ ቡልቡላ": (8.9460, 38.7910),
    "ቦሌ አራብሳ": (8.9520, 38.8550),
    "ጎሮ": (8.9560, 38.8120),
    "ሰሚት": (9.0180, 38.8460),
    "ሰሚት (72)": (9.0150, 38.8380),
    "ሰሚት (3ኛ በር)": (9.0220, 38.8540),
    "ሲኤምሲ": (9.0220, 38.8320),
    "ጉርድ ሾላ": (9.0250, 38.8020),
    "መገናኛ": (9.0200, 38.8010),
    "22 ማዞሪያ": (9.0240, 38.7860),
    "አያት": (9.0250, 38.8680),
    "ኮተቤ": (9.0350, 38.8450),
    "ካራ": (9.0380, 38.8620),

    # --- አቃቂ እና ዱከም ውስጥ ያሉ ሰፈሮች ---
    "አቃቂ": (8.8750, 38.7950),
    "ዱከም": (8.7950, 38.8950),
    "ዱከም ማዕከል": (8.7980, 38.8920),
    "ዱከም ኢንዱስትሪ ዞን": (8.8060, 38.8840),
    "ዱከም ገብርኤል": (8.7910, 38.9010),
    "ዱከም ጎጀብ / መውጫ": (8.7820, 38.9120),

    # --- ቢሾፍቱ ውስጥ ያሉ ሰፈሮች ---
    "ቢሾፍቱ": (8.7525, 38.9785),
    "ቢሾፍቱ ማዕከል": (8.7540, 38.9760),
    "ቢሾፍቱ ባቦጋያ": (8.7820, 38.9980),
    "ቢሾፍቱ ሐይቅ (ሆራ)": (8.7420, 38.9860),
    "ቢሾፍቱ ገብርኤል": (8.7460, 38.9680),
    "ቢሾፍቱ ኢንዱስትሪ / ቃሉ መስመር": (8.7360, 38.9620),
    "ቢሾፍቱ ቁሪ / መግቢያ": (8.7680, 38.9580),

    # --- ቡራዩ ውስጥ ያሉ ሰፈሮች ---
    "ቡራዩ": (9.0320, 38.6520),
    "ቡራዩ ማዕከል": (9.0350, 38.6500),
    "ቡራዩ ገፈርሳ": (9.0550, 38.6450),
    "ቡራዩ ኬላ / ገላን ጉራ": (9.0240, 38.6620),
    "ቡራዩ መልካ ገፈርሳ": (9.0480, 38.6380),

    # --- ሆለታ ውስጥ ያሉ ሰፈሮች ---
    "ሆለታ": (9.0610, 38.5020),
    "ሆለታ ማዕከል": (9.0620, 38.5000),
    "ሆለታ ገብርኤል": (9.0680, 38.4940),
    "ሆለታ ኢንዱስትሪ / አምቦ መስመር": (9.0560, 38.4850),
    "ሆለታ ወደ አዲስ አበባ መውጫ": (9.0600, 38.5220),

    # --- ሱሉልታ ውስጥ ያሉ ሰፈሮች ---
    "ሱሉልታ": (9.1850, 38.7450),
    "ሱሉልታ ማዕከል": (9.1830, 38.7460),
    "ሱሉልታ (140)": (9.1720, 38.7480),
    "ሱሉልታ (ሚዛን)": (9.1920, 38.7420),
    "ሱሉልታ ጫንጮ መስመር": (9.2050, 38.7380),

    # --- ለገጣፎ ውስጥ ያሉ ሰፈሮች ---
    "ለገጣፎ": (9.0650, 38.9450),
    "ለገጣፎ ማዕከል": (9.0680, 38.9480),
    "ለገጣፎ ሲዳ / ኮንዶሚኒየም": (9.0580, 38.9380),
    "ለገጣፎ ድድ / ለገዳዲ": (9.0740, 38.9560),

    # --- ሰንዳፋ ውስጥ ያሉ ሰፈሮች ---
    "ሰንዳፋ": (9.1520, 39.0250),
    "ሰንዳፋ ማዕከል": (9.1540, 39.0230),
    "ሰንዳፋ በኬ": (9.1460, 39.0320),

    # --- ሌሎች አጎራባች ከተሞች ---
    "ጎሐ ጽዮን": (9.6150, 38.2350),
    "ዓለም ገና": (8.9320, 38.5850),
    "ሰበታ": (8.9350, 38.6180),
    "አምቦ": (8.9830, 37.8450),
    "ሞጆ": (8.5910, 39.1180),
    "አዳማ": (8.5410, 39.2690),
}

@st.cache_data(show_spinner=False)
def fetch_live_gps(place_name):
    """በዝርዝሩ ውስጥ ያልተገኘ ቦታ ሲጻፍ ከ OpenStreetMap (Nominatim) የጂፒኤስ መጋጠሚያ ያመጣል"""
    try:
        headers = {"User-Agent": "DispatchTrackerApp/4.0 (ethiopia-logistics)"}
        q = urllib.parse.quote(f"{place_name.strip()}, Ethiopia")
        url = f"https://nominatim.openstreetmap.org/search?q={q}&format=json&limit=1"
        resp = requests.get(url, headers=headers, timeout=5)
        if resp.status_code == 200 and resp.json():
            item = resp.json()[0]
            return float(item["lat"]), float(item["lon"]), item.get("display_name", place_name)
    except Exception:
        pass
    return None

def haversine_km(coord1, coord2):
    lat1, lon1 = coord1
    lat2, lon2 = coord2
    R = 6371.0
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2)**2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2)**2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return round(R * c * 1.25, 2)

def compute_nearest_neighbor_tour(origin_name, origin_coord, stops_dict):
    remaining = list(stops_dict.keys())
    current_name = origin_name
    current_coord = origin_coord
    tour_rows = []
    cumulative_km = 0.0
    step_num = 1

    while remaining:
        best_stop = None
        best_leg_km = float('inf')

        for candidate in remaining:
            cand_coord = stops_dict[candidate]["coord"]
            leg_km = haversine_km(current_coord, cand_coord)
            if leg_km < best_leg_km:
                best_leg_km = leg_km
                best_stop = candidate

        cumulative_km = round(cumulative_km + best_leg_km, 2)
        cand_coord = stops_dict[best_stop]["coord"]
        source_tag = stops_dict[best_stop]["source"]
        tour_rows.append({
            "ቅደም ተከተል": step_num,
            "የጉዞ መስመር": f"{current_name} ➔ {best_stop}",
            "መድረሻ ሰፈር / ከተማ": best_stop,
            "ርቀት ከቀዳሚው (ኪ.ሜ)": best_leg_km,
            "ድምር ርቀት ከመነሻ (ኪ.ሜ)": cumulative_km,
            "ጂፒኤስ (Lat, Lon)": f"{cand_coord[0]:.4f}, {cand_coord[1]:.4f}",
            "ምንጭ": source_tag,
            "_lat": cand_coord[0],
            "_lon": cand_coord[1]
        })
        current_name = best_stop
        current_coord = cand_coord
        remaining.remove(best_stop)
        step_num += 1

    return tour_rows

def match_or_lookup_place(query_text, choices):
    q = query_text.strip()
    if not q:
        return None
    for c in choices:
        if q.lower() == c.lower() or q.lower() in c.lower() or c.lower() in q.lower():
            return {"name": c, "coord": GPS_LOCATIONS[c], "source": "ዝርዝር (GPS)"}
    close = difflib.get_close_matches(q, choices, n=1, cutoff=0.35)
    if close:
        c = close[0]
        return {"name": c, "coord": GPS_LOCATIONS[c], "source": "ዝርዝር (ቅርብ ተዛማጅ)"}
    live = fetch_live_gps(q)
    if live:
        return {"name": f"{q} (Live GPS)", "coord": (live[0], live[1]), "source": "ቀጥታ ጂፒኤስ (OSM)"}
    return None

all_gps_places = sorted(list(GPS_LOCATIONS.keys()))

# ==========================================
# 4. ተከታታይ የጉዞ ቅደም ተከተል (አንድላይ ሲጫን: አንዱ ካለቀ ወደሚቀርበው) እና የመጋዘን LIFO
# ==========================================
st.markdown("---")
st.title("📍 የጂፒኤስ ተከታታይ የማውረጃ እና የመጫኛ ቅደም ተከተል (Nearest Neighbor & LIFO)")

col_o1, col_o2 = st.columns([1, 2])
with col_o1:
    default_o_idx = all_gps_places.index("AMG Holdings - Gelan") if "AMG Holdings - Gelan" in all_gps_places else 0
    selected_origin = st.selectbox("የመነሻ ቦታ (መጋዘን / መነሻ):", all_gps_places, index=default_o_idx, key="gps_tour_origin")

with col_o2:
    typed_stops = st.text_area(
        "የሚጫኑባቸውን / የሚደርሱባቸውን ሰፈሮች ወይም ከተሞች በአዲስ መስመር ወይም በኮማ (,) ጻፍ፦",
        value="ጎተራ(ወንጌላዊት)\nሰሚት(3ኛ በር)\nሰሚት(72)\nሰሚት\nተክለ ሀይማኖት\nሱሉልታ(140)\nሱሉልታ(ሚዛን)",
        height=135,
        key="gps_tour_stops_input"
    )

if typed_stops.strip():
    raw_tokens = [t.strip() for t in typed_stops.replace("\n", ",").split(",") if t.strip()]
    stops_dict = {}
    unmatched_tokens = []

    for tok in raw_tokens:
        res = match_or_lookup_place(tok, all_gps_places)
        if res:
            if res["name"] != selected_origin and res["name"] not in stops_dict:
                stops_dict[res["name"]] = {"coord": res["coord"], "source": res["source"]}
        else:
            unmatched_tokens.append(tok)

    if unmatched_tokens:
        st.warning(f"⚠️ እነዚህ ስሞች በጂፒኤስ ዝርዝርም ሆነ በቀጥታ ጂፒኤስ ፍለጋ አልተገኙም፦ `{', '.join(unmatched_tokens)}`")

    if stops_dict:
        origin_coord = GPS_LOCATIONS[selected_origin]
        tour_list = compute_nearest_neighbor_tour(selected_origin, origin_coord, stops_dict)
        tour_df = pd.DataFrame(tour_list)

        st.success("✅ አንዱ ቦታ ካለቀ ወደሚቀርበው ቅርብ ቦታ እየሄደ የተሰላ የማውረጃ ቅደም ተከተል፦")
        chain_text = f"**{selected_origin}** ➔ " + " ➔ ".join(
            [f"**{row['መድረሻ ሰፈር / ከተማ']}** (+{row['ርቀት ከቀዳሚው (ኪ.ሜ)']} ኪ.ሜ)" for row in tour_list]
        )
        st.markdown(f"🚚 **የጉዞ ሰንሰለት:** {chain_text}")

        display_tour_df = tour_df.drop(columns=["_lat", "_lon"])
        st.dataframe(display_tour_df, use_container_width=True, hide_index=True)

        st.markdown("#### 🏗️ የመጋዘን የመጫኛ ቅደም ተከተል (LIFO — ዘግይቶ የሚወርደው መጀመሪያ በውስጥ ይጫናል):")
        lifo_rows = []
        reversed_tour = list(reversed(tour_list))
        for idx, item in enumerate(reversed_tour, start=1):
            unload_order = item["ቅደም ተከተል"]
            note = "መጀመሪያ ይጫናል (በጣም ውስጥ) — መጨረሻ ይወርዳል" if idx == 1 else (
                "መጨረሻ ይጫናል (በበር አካባቢ) — መጀመሪያ ይወርዳል" if idx == len(reversed_tour) else f"{unload_order}ኛ ሆኖ ይወርዳል"
            )
            lifo_rows.append({
                "የመጫኛ ቅደም ተከተል (በመጋዘን)": idx,
                "ሰፈር / ከተማ": item["መድረሻ ሰፈር / ከተማ"],
                "የማውረጃ ቅደም ተከተል": f"{unload_order}ኛ",
                "ማብራሪያ": note
            })
        st.dataframe(pd.DataFrame(lifo_rows), use_container_width=True, hide_index=True)

        map_points = [{"lat": origin_coord[0], "lon": origin_coord[1]}]
        for r in tour_list:
            map_points.append({"lat": r["_lat"], "lon": r["_lon"]})
        st.markdown("#### 🗺️ የመድረሻ ቦታዎች የጂፒኤስ ካርታ")
        st.map(pd.DataFrame(map_points))

# ==========================================
# 5. የሁሉም ክፍለ ከተሞች ሰፈሮች እና የአጎራባች ከተሞች ሰፈሮች (ርቀት እና የጂፒኤስ ፍለጋ)
# ==========================================
st.markdown("---")
st.title("🛣️ የሁሉም ክፍለ ከተሞች ሰፈሮች እና የአጎራባች ከተሞች ሰፈሮች")

c_a1, c_a2 = st.columns(2)
with c_a1:
    p_from = st.selectbox("የመነሻ ቦታ:", all_gps_places, index=all_gps_places.index("AMG Holdings - Gelan") if "AMG Holdings - Gelan" in all_gps_places else 0, key="gps_from")
with c_a2:
    default_to_idx = all_gps_places.index("ሆለታ ማዕከል") if "ሆለታ ማዕከል" in all_gps_places else 1
    p_to = st.selectbox("የመድረሻ ቦታ:", all_gps_places, index=default_to_idx, key="gps_to")

leg_dist = haversine_km(GPS_LOCATIONS[p_from], GPS_LOCATIONS[p_to])
st.info(f"📏 ከ **{p_from}** (`{GPS_LOCATIONS[p_from][0]:.4f}, {GPS_LOCATIONS[p_from][1]:.4f}`) እስከ **{p_to}** (`{GPS_LOCATIONS[p_to][0]:.4f}, {GPS_LOCATIONS[p_to][1]:.4f}`) ግምታዊ የመንገድ ርቀት: **{leg_dist} ኪ.ሜ**")

with st.expander(f"📋 በጂፒኤስ ዝርዝር ውስጥ የተካተቱ ሁሉንም ({len(all_gps_places)}) ሰፈሮች እና አጎራባች ቦታዎች ይመልከቱ"):
    st.write(", ".join(all_gps_places))

# ==========================================
# 6. የቀጥታ የጂፒኤስ / OpenStreetMap ፍለጋ እና የ Google Maps ሊንክ
# ==========================================
st.markdown("---")
st.title("🗺️ የቀጥታ የጂፒኤስ መፈለጊያ እና የ Google Maps ቀጥታ ሊንክ")

place_query = st.text_input(
    "የሰፈር ወይም የከተማ ስም ያስገቡ (ለምሳሌ፦ ሆለታ ማዕከል፣ ቡራዩ ገፈርሳ፣ ዱከም ኢንዱስትሪ ዞን፣ ቢሾፍቱ ባቦጋያ፣ ሱሉልታ ጫንጮ፣ ለገጣፎ ሲዳ፣ ሰንዳፋ):",
    placeholder="ለምሳሌ፦ Holeta Ethiopia ወይም Burayu Gefersa"
)

if place_query.strip():
    encoded_query = urllib.parse.quote(place_query.strip())
    gmaps_search_url = f"https://www.google.com/maps/search/?api=1&query={encoded_query}"
    st.markdown(f"### 🔗 [በ Google Maps ላይ '{place_query.strip()}' ለመክፈት እዚህ ይጫኑ]({gmaps_search_url})")

    live_res = fetch_live_gps(place_query.strip())
    if live_res:
        lat, lon, display_name = live_res
        st.success(f"📍 የተገኘ የጂፒኤስ መገኛ (OpenStreetMap): **{display_name}**")
        st.write(f"ኬክሮስ እና ኬንትሮስ (Lat, Lon): `{lat}, {lon}`")
        st.map(pd.DataFrame({"lat": [float(lat)], "lon": [float(lon)]}))
    else:
        st.info("ℹ️ በ OpenStreetMap ውስጥ ዝርዝር ባይገኝም፣ ከላይ ያለውን የ **Google Maps ሊንክ** ተጭነው ማየት ይችላሉ።")
