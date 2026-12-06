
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
SEFER_EXCEL_FILE = "addis_ababa_sefer_list_amharic.xlsx"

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
# በአማርኛ የተተረጎሙ 245+ ሰፈሮች እና አካባቢዎች የጂፒኤስ መጋጠሚያዎች (GPS Coordinates)
# ==========================================
DEFAULT_GPS_LOCATIONS = {
    "ንፋስ ስልክ ላፍቶ": (8.957736, 38.727497),
    "አዲስ ከተማ ክፍለ ከተማ": (9.038618, 38.728982),
    "ልደታ ክፍለ ከተማ": (9.019503, 38.730401),
    "አቃቂ ቃሊቲ": (8.901369, 38.800356),
    "ቦሌ": (8.986718, 38.793396),
    "የካ": (9.049976, 38.833961),
    "ኮልፌ ቀራኒዎ": (9.004964, 38.687485),
    "ቂርቆስ ክፍለ ከተማ": (9.002331, 38.756413),
    "ሲሲዲ": (9.072937, 38.894443),
    "ለገ ጣፎ": (9.066457, 38.888222),
    "ለቡ መብራት ሀይል": (8.948261, 38.733709),
    "ሀርቡ ሸት": (8.95, 38.73333),
    "ለቡ": (8.961137, 38.725421),
    "ላፍቶ": (8.947058, 38.744328),
    "ሐና": (8.934602, 38.744402),
    "ግሬት አካቺ": (8.96667, 38.73333),
    "ኳስ ሜዳ": (9.037854, 38.727372),
    "ሃብተጊዮርጊስ ድልድይ": (9.03403, 38.743541),
    "ሃደሬ ሰፈር": (9.027924, 38.739169),
    "መሳለሚያ": (9.033816, 38.724962),
    "ሰባተኛ": (9.029173, 38.732936),
    "ቢስ መብራት": (9.034858, 38.746054),
    "ተክለሃይማኖት": (9.028537, 38.743412),
    "አማኑኤል አካባቢ": (9.027952, 38.723093),
    "አሜሪካን ጊቢ": (9.032303, 38.742394),
    "አባኮራን ሰፈር": (9.040467, 38.739948),
    "አዲስ ከተማ አካባቢ": (9.023691, 38.733712),
    "ወረዳ ፫": (9.029666, 38.72146),
    "ጎላ ሚካኤል አካባቢ": (9.025922, 38.747813),
    "ሰሜን መዘጋጃ": (9.053367, 38.742386),
    "ልኳንዳ": (9.033377, 38.708354),
    "መድሃኒዓለም": (9.051802, 38.721554),
    "ሩፋኤል አካባቢ": (9.058701, 38.727398),
    "ሸጎሌ": (9.063156, 38.720178),
    "አስራስምንት": (9.033653, 38.714513),
    "አባዲና አካባቢ": (9.0536, 38.734626),
    "እንቁላል ፋብሪካ": (9.048895, 38.737812),
    "ኮልፌ ታይዋን አካባቢ": (9.04436, 38.718311),
    "ኮሎቦ": (9.06667, 38.73333),
    "ዊንጌት": (9.056811, 38.713391),
    "ፓስተር": (9.046365, 38.731868),
    "መገናኛ": (9.019615, 38.801673),
    "የካ (መገናኛ / የካ)": (9.024348, 38.798848),
    "አብነት አደባባይ": (9.020336, 38.733281),
    "ለገሐር አካባቢ": (9.011645, 38.753104),
    "ልደታ": (9.011081, 38.736668),
    "ሞላ ማሩ": (9.022731, 38.735525),
    "ሜክሲኮ": (9.010388, 38.744549),
    "ቀጠና ሁለት": (9.011528, 38.719939),
    "ብሔራዊ": (9.016543, 38.75232),
    "አምባሳደር": (9.018305, 38.754034),
    "አገናኝደቂቅ ፕሮጀክት": (9.015067, 38.748526),
    "ኮካ ኮላ": (9.016537, 38.729965),
    "ዳርማር": (9.0138, 38.734347),
    "ጆስ ሃንሰን": (9.019079, 38.734958),
    "ጌጃ ሰፈር": (9.017362, 38.7384),
    "ጎማ ቁጠባ": (9.016605, 38.746286),
    "ጦር ሃይሎች": (9.011485, 38.724103),
    "ሰላም ሰፈር": (9.013118, 38.831671),
    "የካ ቦሌ ቦታ": (9.0, 38.85),
    "ሳሪስ": (8.953249, 38.763621),
    "ሳሪስ አቦ አካባቢ": (8.944979, 38.768078),
    "አዲስ": (8.95, 38.76667),
    "አዲስ ሰፈር አካባቢ": (8.956871, 38.771549),
    "መቻሬ ሜዳ አካባቢ": (8.996951, 38.733979),
    "መካኒሳ": (8.971914, 38.730531),
    "መካኒሳ ኣቦ": (8.982729, 38.734215),
    "ሳር ቤት": (8.995413, 38.73771),
    "ሶስት ቁጥር": (8.992729, 38.717151),
    "ብስራተ ገብርኤል": (8.991896, 38.726404),
    "ቫቲካን": (8.988582, 38.737325),
    "ኤኤሲኤምዋይ መኖሪያ ቤት": (8.972109, 38.732296),
    "ሽሮሜዳ": (9.060533, 38.761369),
    "መነን": (9.051405, 38.758811),
    "ሩዋንዳ": (8.991795, 38.779321),
    "ቦሌ ሚካኤል አካባቢ": (8.980797, 38.774756),
    "ወሎ ሰፈር አካባቢ": (8.993469, 38.774558),
    "ግሂሊፍፋለግን ምንጭ": (9.0, 38.78333),
    "ገርጂ አካባቢ": (8.995379, 38.809485),
    "ንፍሮ ሰፈር": (9.065769, 38.691695),
    "አስኮ ብርጭቆ ፋብሪካ አካባቢ": (9.063174, 38.69912),
    "አስኮ አካባቢ": (9.06591, 38.693457),
    "ስንሻይን ሪል ስቴት": (9.031922, 38.851154),
    "ቦሌ አያት": (9.038415, 38.862395),
    "አያት": (9.034573, 38.846055),
    "ካራ": (9.041921, 38.860959),
    "ካራ አሎ": (9.039291, 38.851337),
    "ኮተቤ": (9.037128, 38.839852),
    "ድጃዝማች አሉላ እርሻ": (9.02709, 38.85435),
    "ገዋሳ": (9.01667, 38.9),
    "ገፈርሳ ሸት": (9.054778, 38.646004),
    "ጐራ": (8.81667, 38.9),
    "ቃበና": (8.899903, 38.76674),
    "መሿለኪያ": (9.007097, 38.758938),
    "መናሃሪያ ካዛንቺስ": (9.02029, 38.767704),
    "ቀበና": (9.0349, 38.778604),
    "አዋሬ": (9.02706, 38.775463),
    "ኡራኤል": (9.010937, 38.775012),
    "እንደራሴ": (9.017503, 38.776378),
    "ኦሎምፒያ": (9.003915, 38.768119),
    "ካዛንቺስ": (9.015928, 38.771222),
    "ሞቢል": (9.001637, 38.718764),
    "አጉስታ": (9.005916, 38.717196),
    "ኩርቱሜ ምንጭ": (9.0, 38.7),
    "ኮልፌ ቀራኒዮ": (9.016434, 38.717196),
    "ዘነበወርቅ": (8.987113, 38.707801),
    "መኒሳ": (8.95, 38.71667),
    "ረጲ": (8.978124, 38.68397),
    "ርቱ ቦታ": (8.95, 38.7),
    "አየርጤና": (8.983575, 38.697148),
    "ኮሺም": (8.966636, 38.666793),
    "ጀሞ": (8.959965, 38.71148),
    "ላንቻ": (8.989616, 38.759758),
    "መስቀል ፍላወር": (8.988012, 38.764264),
    "ሪቼ": (9.002765, 38.760431),
    "ቄራ": (8.98478, 38.750242),
    "በቅሎ ቤት": (8.998329, 38.758428),
    "ቡልጋሪያ": (8.994452, 38.74793),
    "ባንትዪከቱ": (8.98333, 38.76667),
    "ጉለሌ ባታ": (8.96667, 38.75),
    "አምስት ኪሎ": (9.037716, 38.762676),
    "ራስ መኮንን ድልድይ": (9.03967, 38.756345),
    "ሰራተኛ ሰፈር": (9.033596, 38.756097),
    "ሰባራ ባቡር": (9.038689, 38.748078),
    "ስድስት ኪሎ": (9.047562, 38.760676),
    "ሾላ": (9.048256, 38.746351),
    "አራት ኪሎ": (9.032948, 38.763382),
    "አሮጌ ቄራ አካባቢ": (9.026407, 38.754713),
    "እሪ በከንቱ አካባቢ": (9.028942, 38.760183),
    "ውቤ በረሃ": (9.041034, 38.754004),
    "ዮሃንስ": (9.042864, 38.745688),
    "ዳትሰን ሰፈር": (9.043488, 38.747354),
    "ዶሮ ማነቂያ": (9.034085, 38.751834),
    "ገዳም ሰፈር": (9.038943, 38.750282),
    "ጊዮርጊስ": (9.035967, 38.752381),
    "ጣሊያን ሰፈር": (9.036283, 38.747472),
    "ፒያሳ አካባቢ": (9.033698, 38.754754),
    "ፖስታ ቤት": (9.021564, 38.753096),
    "ሚሊተሪ ተራ": (9.031747, 38.738765),
    "መሶብ ተራ": (9.027764, 38.736804),
    "ምናለሽ ተራ": (9.02576, 38.736951),
    "ምንጣፍ ተራ": (9.031731, 38.740561),
    "ሰሃን ተራ": (9.031417, 38.735494),
    "ሳጥን ተራ": (9.03203, 38.734973),
    "ሶማሌ ተራ": (9.030707, 38.745712),
    "ሸማ ተራ": (9.028371, 38.736632),
    "ሸራ ተራ": (9.030766, 38.735902),
    "ሸክላ ተራ": (9.025751, 38.737921),
    "ሻንጣ ተራ": (9.031123, 38.739305),
    "በርበሬ ተራ": (9.026277, 38.740507),
    "ቦምብ ተራ": (9.029303, 38.739655),
    "አውቶብስ ተራ": (9.033982, 38.732236),
    "ኮርቻ ተራ": (9.026047, 38.737123),
    "ወርቅ ተራ": (9.032232, 38.737013),
    "ዱባይ ተራ": (9.031301, 38.738233),
    "ዶሮ ተራ": (9.027206, 38.736189),
    "ጎማ ተራ": (9.02768, 38.740457),
    "ጎጃም በረንዳ": (9.034935, 38.739912),
    "ጨው በረንዳ": (9.036969, 38.73822),
    "ጭድ ተራ": (9.024714, 38.7375),
    "ፍራሽ ተራ": (9.030994, 38.740605),
    "አጠና ተራ አካባቢ": (9.04089, 38.714103),
    "ጭድ ተራ አካባቢ": (9.037531, 38.721329),
    "ሰንጋ ተራ": (9.01491, 38.746959),
    "በግ ተራ": (8.997714, 38.747858),
    "ጎተራ": (8.982078, 38.758468),
    "አትክልት ተራ": (9.034459, 38.748067),
    "ኡላ ሥላሴ ቤተ ክርስቲያን": (8.916903, 38.718221),
    "ገብረ ክርስቶስ ቤተ ክርስቲያን": (8.98333, 38.71667),
    "የወረዳ 11 አስተዳደር ጽ/ቤት": (8.996939, 38.807903),
    "ጌጃ ጊዮርጊስ ቤተ ክርስቲያን": (8.86667, 38.66667),
    "ቃጂማ ጊዮርጊስ ቤተ ክርስቲያን": (8.83333, 38.63333),
    "ሰበታ ገብርኤል ቤተ ክርስቲያን": (8.91667, 38.61667),
    "ሊደታ ገብሬል በተ ክሪስቲያን": (9.01667, 38.7),
    "ላፍቶ (ላፍቶ / ለቡ)": (8.95, 38.75),
    "ሃርቡ ቦታ": (8.91667, 38.68333),
    "ሹሉፊ": (8.9, 38.65),
    "ቦሌ (ሲኤምሲ / ሰሚት)": (8.96667, 38.9),
    "መኖሌ": (8.93333, 38.88333),
    "ኡላን ኡላ ሸት": (8.95, 38.9),
    "ቱግ ካባና": (8.93333, 38.78333),
    "አቃቂ ቦታ": (8.91667, 38.8),
    "ቦሎ ዶዮ": (8.91667, 38.88333),
    "ገላን ቦታ": (8.91667, 38.85),
    "ሰልባኔ": (8.9, 38.78333),
    "ኮተቤ (ቦሌ አየር ማረፊያ / ጌርጂ)": (8.95, 38.83333),
    "ኮተቤ ሸት": (8.96667, 38.83333),
    "ጉጄ ሸት": (9.05114, 38.66922),
    "መደሮ": (9.08333, 38.83333),
    "ጭሌሎ": (9.07197, 38.92267),
    "ጋዪ": (8.98333, 38.95),
    "ሆላ": (9.1, 38.93333),
    "ለገ ዳዲ": (9.08333, 38.91667),
    "ጣፎ ሸት": (9.00974, 38.90567),
    "ጉጄ": (9.03333, 38.61667),
    "ወረገኑ": (9.01667, 38.63333),
    "አቡዬ": (9.15, 38.85),
    "አቡዬ ሸት": (9.2, 38.88333),
    "ኡዳማ": (9.13333, 38.88333),
    "ወጂ": (9.18333, 38.88333),
    "ወጂ ሸት": (9.16667, 38.88333),
    "ወለጌ": (9.15, 38.93333),
    "በዲ": (9.11667, 38.65),
    "ጋለዪ": (9.15, 38.7),
    "ገርቢ": (9.16667, 38.66667),
    "ጎሎሌ ሰንጎታ": (9.18333, 38.63333),
    "ሐሙስ ገበያ": (9.13333, 38.6),
    "ኢሌቲ": (9.16667, 38.6),
    "ቢሌዎ ሸት": (9.16667, 38.75),
    "ዳዶ": (9.2, 38.68333),
    "ዲማ": (9.16667, 38.76667),
    "ጎሮ": (9.18333, 38.71667),
    "ኢላኒ ሸት": (9.2, 38.78333),
    "ቃሶ": (9.16667, 38.8),
    "ሮጎጎ ሸት": (9.2, 38.75),
    "ቱሉ ለንጫ": (9.15, 38.76667),
    "አረብሳ": (8.95, 38.93333),
    "ጨፌ ቡኪ": (8.85, 38.93333),
    "ደካ ሰደን": (8.86667, 38.85),
    "ኮራ": (8.81667, 38.95),
    "መንደሎ": (8.81667, 38.88333),
    "ወደሶ": (8.86667, 38.86667),
    "ወዩ": (8.88333, 38.9),
    "ዊልሶ": (8.8, 38.85),
    "የረር ኮረብታ": (8.81667, 38.91667),
    "አዳ": (8.86667, 38.6),
    "ቦነያ": (8.81667, 38.65),
    "ዳሊታ": (8.88333, 38.63333),
    "ቃጂማ ቦታ": (8.85, 38.63333),
    "ቃቄ ሸት": (8.85, 38.6),
    "ቆርኬ": (8.96667, 38.63333),
    "አቃቂ ሐይቅ": (8.81667, 38.71667),
    "አንዶዴ (1)": (8.81667, 38.73333),
    "አንዶዴ (2)": (8.85, 38.76667),
    "ቦሌ ሸት": (8.86667, 38.73333),
    "ዳወራ ጉዶ": (8.8, 38.75),
    "ደምቢ": (8.81667, 38.81666),
    "ገራዶ": (8.8, 38.78333),
    "ገወራ ጤና": (8.8, 38.71667),
    "ትንሽ አቃቂ": (8.83333, 38.71667),
    "መረኑ": (8.81667, 38.8),
    "ቱሉ ዲምቱ": (8.85, 38.81666),
    "ያሚዋጆ": (8.83333, 38.68333),
    "ዩዩ": (8.86667, 38.7),
    "ሲግናል": (9.023256, 38.783935),
    "AMG Holdings - Gelan": (8.8365, 38.7655),
}

@st.cache_data(show_spinner=False)
def load_gps_locations():
    locations = dict(DEFAULT_GPS_LOCATIONS)
    if os.path.exists(SEFER_EXCEL_FILE):
        try:
            sefer_df = pd.read_excel(SEFER_EXCEL_FILE, sheet_name="ሁሉም ሰፈሮች", engine='openpyxl')
            for _, row in sefer_df.iterrows():
                am_name = str(row.get("ስም በአማርኛ (name:am)", "")).strip()
                osm_name = str(row.get("ስም (OSM)", "")).strip()
                lat = row.get("Latitude")
                lon = row.get("Longitude")
                if pd.notna(lat) and pd.notna(lon):
                    place_label = am_name if am_name and am_name.lower() != "nan" else osm_name
                    if place_label and place_label.lower() != "nan":
                        coord = (round(float(lat), 6), round(float(lon), 6))
                        if place_label not in locations:
                            locations[place_label] = coord
                        elif locations[place_label] != coord:
                            area = str(row.get("የመገኛ አካባቢ (ግምታዊ)", "")).strip()
                            alt_label = f"{place_label} ({area})" if area and area.lower() != "nan" else f"{place_label} #{int(row['#'])}"
                            locations[alt_label] = coord
        except Exception:
            pass
    return locations

GPS_LOCATIONS = load_gps_locations()

@st.cache_data(show_spinner=False)
def fetch_live_gps(place_name):
    """በዝርዝሩ ውስጥ ያልተገኘ ቦታ ሲጻፍ ከ OpenStreetMap (Nominatim) የጂፒኤስ መጋጠሚያ ያመጣል"""
    try:
        headers = {"User-Agent": "DispatchTrackerApp/5.0 (ethiopia-logistics)"}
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
        value="ለቡ መብራት ሀይል\nአብነት አደባባይ\nሰላም ሰፈር\nሪቼ\nኮተቤ\nለገ ጣፎ",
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
# 5. የሰፈሮች ርቀት እና የጂፒኤስ ፍለጋ
# ==========================================
st.markdown("---")
st.title("🛣️ የሰፈሮች እና አካባቢዎች የጂፒኤስ ርቀት ማስያዣ")

c_a1, c_a2 = st.columns(2)
with c_a1:
    p_from = st.selectbox("የመነሻ ቦታ:", all_gps_places, index=all_gps_places.index("AMG Holdings - Gelan") if "AMG Holdings - Gelan" in all_gps_places else 0, key="gps_from")
with c_a2:
    default_to_idx = all_gps_places.index("ለገ ጣፎ") if "ለገ ጣፎ" in all_gps_places else 1
    p_to = st.selectbox("የመድረሻ ቦታ:", all_gps_places, index=default_to_idx, key="gps_to")

leg_dist = haversine_km(GPS_LOCATIONS[p_from], GPS_LOCATIONS[p_to])
st.info(f"📏 ከ **{p_from}** (`{GPS_LOCATIONS[p_from][0]:.4f}, {GPS_LOCATIONS[p_from][1]:.4f}`) እስከ **{p_to}** (`{GPS_LOCATIONS[p_to][0]:.4f}, {GPS_LOCATIONS[p_to][1]:.4f}`) ግምታዊ የመንገድ ርቀት: **{leg_dist} ኪ.ሜ**")

with st.expander(f"📋 በጂፒኤስ ዝርዝር ውስጥ የተካተቱ ሁሉንም ({len(all_gps_places)}) ሰፈሮች እና አካባቢዎች ይመልከቱ"):
    st.write(", ".join(all_gps_places))

# ==========================================
# 6. የቀጥታ የጂፒኤስ / OpenStreetMap ፍለጋ እና የ Google Maps ሊንክ
# ==========================================
st.markdown("---")
st.title("🗺️ የቀጥታ የጂፒኤስ መፈለጊያ እና የ Google Maps ቀጥታ ሊንክ")

place_query = st.text_input(
    "የሰፈር ወይም የከተማ ስም ያስገቡ (ለምሳሌ፦ ለቡ መብራት ሀይል፣ አብነት አደባባይ፣ ኳስ ሜዳ፣ ለገ ጣፎ):",
    placeholder="ለምሳሌ፦ Lebu Mebrathayil ወይም Lege Tafo"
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
