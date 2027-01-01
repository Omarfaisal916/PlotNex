import base64
import html
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

# ============================================================
# PLOTNEX | Scientific Data Explorer
# Keep app.py and glass_data.xlsx in the same folder.
# ============================================================

APP_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = APP_DIR / "glass_data.xlsx"

st.set_page_config(
    page_title="Plotnex - Radiation Shielding Analysis",
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ----------------------------- THEME -----------------------------
st.markdown(
    """
    <style>
@import url('https://fonts.googleapis.com/css2?family=Source+Serif+4:opsz,wght@8..60,600;8..60,700&family=Source+Sans+3:wght@400;600;700&display=swap');
:root{--navy:#0B2545;--maroon:#7A1F35;--gold:#B8903C;--ivory:#F7F5F0;--ink:#1C2433;--pink:#F4A6C0;}
.stApp{background:var(--ivory);color:var(--ink);font-family:'Source Sans 3',sans-serif;}
[data-testid="stSidebar"],[data-testid="collapsedControl"],header[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"],#MainMenu,footer{display:none!important;}
.block-container{padding-top:1.25rem;max-width:1400px;}
h1,h2,h3,.brand-lockup b,.landing-title,.info-card .big{font-family:'Source Serif 4',serif!important;color:var(--navy)!important;}
[data-testid="stWidgetLabel"] p,[data-testid="stMarkdownContainer"],[data-testid="stExpander"] summary p{color:var(--ink);}
.brand-lockup{display:flex;align-items:center;gap:.6rem;}
.brand-lockup img{width:52px;height:52px;object-fit:contain;}
.brand-lockup small{display:block;font-size:.55rem;letter-spacing:.1em;color:var(--maroon);}
.topnav-rule{height:4px;margin:.6rem 0 1.3rem;background:var(--navy);border-bottom:2px solid var(--gold);}
.stButton button,.stDownloadButton button,.hero-link-button{background:#fff!important;border:1px solid var(--navy)!important;border-radius:4px!important;text-decoration:none!important;}
.stButton button p,.stDownloadButton button p,.hero-link-button{color:var(--navy)!important;font-weight:700;}
.stButton button:hover{border-color:var(--gold)!important;box-shadow:0 0 0 2px var(--gold);}
.stButton button[kind="primary"]{background:var(--navy)!important;}
.stButton button[kind="primary"] p{color:#fff!important;}
.st-key-topnav_plans button{background:var(--pink)!important;border-color:#C2557E!important;}
.st-key-topnav_plans button p{color:#4A0F26!important;}
.st-key-topnav_plans button,.st-key-topnav_credits button{min-height:2rem;padding:.1rem .4rem;}
.hero-link-button{display:inline-flex;padding:.55rem 1rem;}
.landing-hero{display:flex;flex-wrap:wrap;gap:2rem;align-items:center;justify-content:space-between;padding:2.6rem;margin-bottom:1.2rem;background:#fff;border-top:6px solid var(--maroon);box-shadow:0 8px 28px rgba(11,37,69,.10);}
.landing-copy{flex:1 1 340px;}
.landing-side-art{flex:1 1 340px;}
.landing-side-art img{width:100%;border-radius:6px;}
.landing-title{font-size:clamp(2.4rem,4.5vw,4rem);line-height:1.08;font-weight:700;}
.landing-subtitle{font-weight:700;color:var(--maroon);margin:.6rem 0;}
.landing-kicker,.eyebrow,.section-label{color:var(--maroon);font-weight:700;letter-spacing:.14em;text-transform:uppercase;font-size:.75rem;}
.steps{display:flex;flex-wrap:wrap;gap:1rem;margin:1.2rem 0;}
.step{flex:1 1 230px;background:var(--navy);border-bottom:6px solid var(--gold);border-radius:6px;padding:1.2rem;}
.step span{display:inline-grid;place-items:center;width:2.4rem;height:2.4rem;border-radius:50%;background:var(--gold);color:var(--navy);font-weight:700;font-size:1.2rem;}
.step b{display:block;color:#fff;font-size:1.15rem;margin:.6rem 0 .2rem;}
.step p{color:#DCE3EE;margin:0;}
.hero,.info-card,.step-card,div[data-testid="stMetric"]{background:#fff;border:1px solid #E2DDD0;border-top:3px solid var(--gold);border-radius:6px;padding:1rem 1.2rem;margin-bottom:.9rem;box-shadow:0 3px 12px rgba(11,37,69,.06);}
.info-card{height:100%;}
.preview-heading{padding:1.1rem 0 .4rem;}
[data-testid="stFileUploaderDropzone"]{background:#fff;border:2px dashed var(--navy);}
.pro-card{background:linear-gradient(135deg,#FBD3E0,#F4A6C0);border:2px solid #C2557E;border-radius:6px;padding:1rem 1.2rem;color:#4A0F26;box-shadow:0 8px 24px rgba(194,85,126,.35);}
.pro-card .big{font-size:1.65rem;font-weight:700;}
@media(max-width:640px){
.block-container{padding:.8rem .8rem 2rem;}
[data-testid="stHorizontalBlock"]:has(.st-key-topnav_home){flex-direction:row!important;flex-wrap:wrap!important;gap:.4rem!important;}
[data-testid="stHorizontalBlock"]:has(.st-key-topnav_home)>div{min-width:0!important;flex:1 1 30%!important;width:auto!important;}
[data-testid="stHorizontalBlock"]:has(.st-key-topnav_home)>div:first-child{flex-basis:100%!important;}
[data-testid="stHorizontalBlock"]:has(.st-key-topnav_home) button{min-height:2.3rem;padding:.2rem .3rem;}
[data-testid="stHorizontalBlock"]:has(.st-key-topnav_home) button p{font-size:.75rem;line-height:1.15;}
.landing-hero{padding:1.2rem;gap:1rem;}
.landing-side-art,.landing-copy{flex-basis:100%;}
.landing-title{font-size:2.1rem;}
.hero h1{font-size:1.6rem;}
}
</style>
    """,
    unsafe_allow_html=True,
)

# ----------------------------- LOGO AND PICTURE -----------------------------
def svg_uri(svg):
    return "data:image/svg+xml;base64," + base64.b64encode(svg.encode()).decode()

LOGO = svg_uri("""<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'><path d='M32 2 58 12v20c0 15-11 25-26 30C17 57 6 47 6 32V12Z' fill='#0B2545' stroke='#B8903C' stroke-width='3'/><g fill='#B8903C'><circle cx='32' cy='30' r='4'/><path d='M28 23 22 13a20 20 0 0 1 20 0l-6 10a8 8 0 0 0-8 0ZM40 30h12a20 20 0 0 1-10 17l-6-10a8 8 0 0 0 4-7ZM28 37l-6 10a20 20 0 0 1-10-17h12a8 8 0 0 0 4 7Z'/></g></svg>""")

HERO_PICTURE = svg_uri("""<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 520 340' font-family='Arial' font-size='15'><rect width='520' height='340' fill='#0B2545'/><circle cx='75' cy='160' r='45' fill='#E8B93C'/><g fill='#0B2545'><circle cx='75' cy='160' r='8'/><path d='M67 146 55 125a40 40 0 0 1 40 0L83 146a16 16 0 0 0-16 0ZM91 160h24a40 40 0 0 1-20 35l-12-21a16 16 0 0 0 8-14ZM67 174l-12 21a40 40 0 0 1-20-35h24a16 16 0 0 0 8 14Z'/></g><g stroke='#FF8A65' stroke-width='5' stroke-dasharray='14 7'><path d='M130 110H255M130 160H255M130 210H255'/></g><rect x='255' y='60' width='75' height='200' fill='#8FD8D2' opacity='.75' stroke='#fff' stroke-width='3'/><path d='M330 160H465' stroke='#FF8A65' stroke-width='2' stroke-dasharray='8 10'/><rect x='465' y='115' width='28' height='90' rx='6' fill='#B8903C'/><g fill='#fff' text-anchor='middle'><text x='75' y='300'>Source</text><text x='292' y='300'>Glass shield</text><text x='460' y='300'>Detector</text></g></svg>""")

# ----------------------------- PDF DOWNLOAD -----------------------------
def figure_to_pdf(fig):
    """Redraw a Plotly figure with Matplotlib and return it as PDF bytes."""
    from matplotlib.figure import Figure

    page = Figure(figsize=(11.7, 8.3))
    ax = page.subplots()
    labelled = False
    for trace in fig.data:
        if trace.type == "heatmap":
            image = ax.imshow(np.array(trace.z, dtype=float), aspect="auto", cmap="viridis")
            ax.set_xticks(range(len(trace.x)), [str(v) for v in trace.x], rotation=90, fontsize=7)
            ax.set_yticks(range(len(trace.y)), [str(v) for v in trace.y], fontsize=7)
            page.colorbar(image, ax=ax)
            continue
        color = getattr(trace.marker, "color", None)
        color = color if isinstance(color, str) else None
        if trace.type == "bar":
            draw = ax.barh if trace.orientation == "h" else ax.bar
            draw([v for v in (trace.y if trace.orientation == "h" else trace.x)],
                 list(trace.x if trace.orientation == "h" else trace.y), color=color)
        else:
            style = "o" if trace.mode == "markers" else ("o-" if "markers" in (trace.mode or "") else "-")
            line_color = getattr(trace.line, "color", None) if getattr(trace, "line", None) else None
            ax.plot(list(trace.x), list(trace.y), style, color=line_color or color, label=trace.name, markersize=4)
            labelled = labelled or bool(trace.name)
    if fig.layout.xaxis.type == "log" and fig.data[0].type != "heatmap":
        ax.set_xscale("log")
        ax.xaxis.set_major_formatter("{x:g}")  # plain numbers, no mathtext
        ax.xaxis.set_minor_formatter("")
    if fig.layout.yaxis.type == "log":
        ax.set_yscale("log")
        ax.yaxis.set_major_formatter("{x:g}")  # plain numbers, no mathtext
        ax.yaxis.set_minor_formatter("")
    ax.set_title(fig.layout.title.text or "PLOTNEX graph")
    ax.set_xlabel(fig.layout.xaxis.title.text or "")
    ax.set_ylabel(fig.layout.yaxis.title.text or "")
    if labelled:
        ax.legend(fontsize=8)
    page.tight_layout()
    buffer = BytesIO()
    page.savefig(buffer, format="pdf")
    return buffer.getvalue()

def pdf_button(fig, name):
    st.download_button("Download graph (PDF)", figure_to_pdf(fig), f"plotnex_{name}.pdf",
                       "application/pdf", key=f"pdf_{name}")

# ----------------------------- PARAMETER INFO -----------------------------
PARAMETER_INFO = {
    "MAC": ("Mass Attenuation Coefficient", "cm²/g", "Describes how strongly a material attenuates radiation per unit mass."),
    "LAC": ("Linear Attenuation Coefficient", "cm⁻¹", "Describes attenuation per unit thickness of a material."),
    "HVL": ("Half Value Layer", "cm", "Material thickness needed to reduce the radiation intensity to half its initial value."),
    "TVL": ("Tenth Value Layer", "cm", "Material thickness needed to reduce the radiation intensity to one tenth."),
    "MFP": ("Mean Free Path", "cm", "Average distance travelled before an interaction."),
    "Neff": ("Effective Electron Density", "electrons/g", "An effective measure of electron density in the material."),
    "Ceff": ("Effective Conductivity", "S/m", "Effective conductivity value reported in the supplied workbook."),
    "ACS": ("Atomic Cross Section", "cm²/atom", "Atomic interaction cross-section parameter reported in the workbook."),
    "ECS": ("Electronic Cross Section", "cm²/electron", "Electronic interaction cross-section parameter reported in the workbook."),
    "Zeff": ("Effective Atomic Number", "", "An effective atomic-number measure for the material."),
    "R": ("Radiation Protection Efficiency", "%", "Radiation protection efficiency parameter reported in the workbook."),
    "Zeq": ("Equivalent Atomic Number", "", "Equivalent atomic-number parameter reported in the workbook."),
}
# ----------------------------- EDIT: YOUR GROUP -----------------------------
# Put photos and the background picture in an "assets" folder beside app.py.
TEAM = [
    {"name": "OMAR FAISAL", "role": "DEVELOPER", "photo": "member1.jpg"},
    {"name": "HASIFF AMSYAR", "role": "DEVELOPER", "photo": "member2.jpg"},
    {"name": "ALIFF DARWIS", "role": "DEVELOPER", "photo": "member3.jpg"},
    {"name": "AMMAR ZHAFRI", "role": "DEVELOPER", "photo": "member4.jpg"},
    {"name": "DR. NAZIRUL NAZRIN", "role": "Project Supervisor", "photo": "supervisor.jpg"},
]
CREDITS_BACKGROUND = "credits_bg.jpg"

# ----------------------------- SUBSCRIPTION (FOR LATER) -----------------------------
PLANS_ENABLED = False          # keep False until payments and logins exist
PREMIUM_FEATURES = set()       # later, e.g. {"heatmap", "ranking"}

def has_access(feature):
    """Single gate for paid features. Use: if has_access("heatmap"): ..."""
    if not PLANS_ENABLED or feature not in PREMIUM_FEATURES:
        return True
    return st.session_state.get("plan") == "pro"

# Plain-language reading guide for beginners.
BETTER = {"MAC": "Higher", "LAC": "Higher", "R": "Higher", "HVL": "Lower", "TVL": "Lower", "MFP": "Lower"}

def beginner_tip(parameter):
    if parameter in BETTER:
        st.info(f"How to read this: **{BETTER[parameter]} {parameter} means better shielding** at the same photon energy.")

def data_uri(filename):
    path = APP_DIR / "assets" / filename
    if not path.is_file():
        return None
    kind = "png" if path.suffix.lower() == ".png" else "jpeg"
    return f"data:image/{kind};base64,{base64.b64encode(path.read_bytes()).decode()}"

SAMPLE_COLORS = ["#0B2545", "#7A1F35", "#B8903C", "#1D7874", "#4A6FA5", "#8E5572", "#5C7A29", "#D1603D"]

# ----------------------------- DATA HELPERS -----------------------------
@st.cache_data(show_spinner=False)
def get_sheet_names(file_bytes):
    return pd.ExcelFile(BytesIO(file_bytes)).sheet_names

@st.cache_data(show_spinner="Reading data...")
def load_parameter(file_bytes, sheet_name):
    """Read the parameter layout used by the supplied Phy-X workbook."""
    raw = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name, header=None)
    if raw.empty or raw.shape[1] < 3:
        raise ValueError("This worksheet does not contain the expected parameter table.")

    header_row = None
    first_sample_col = None

    # Find the row containing sample labels. The supplied workbook stores
    # energy in column A, optional source label in B, and samples from C.
    for row_idx in range(min(10, len(raw))):
        values = raw.iloc[row_idx, 2:].tolist()
        names = [str(v).strip() for v in values if pd.notna(v) and str(v).strip()]
        if len(names) >= 2:
            header_row, first_sample_col = row_idx, 2
            break

    if header_row is None:
        raise ValueError(f"Could not find glass sample headings in worksheet '{sheet_name}'.")

    sample_columns = []
    for col_idx in range(first_sample_col, raw.shape[1]):
        value = raw.iat[header_row, col_idx]
        if pd.notna(value) and str(value).strip():
            sample_columns.append((col_idx, str(value).strip()))

    data_rows = raw.iloc[header_row + 1:, :].copy()
    energy = pd.to_numeric(data_rows.iloc[:, 0], errors="coerce")
    output = pd.DataFrame({"Energy (MeV)": energy})

    for col_idx, sample_name in sample_columns:
        name, n = sample_name, 2
        while name in output.columns:
            name, n = f"{sample_name}_{n}", n + 1
        output[name] = pd.to_numeric(data_rows.iloc[:, col_idx], errors="coerce")

    output = output.dropna(subset=["Energy (MeV)"]).dropna(axis=1, how="all").reset_index(drop=True)

    # Make repeated sample labels unique if they occur.
    seen, unique_cols = {}, []
    for col in output.columns:
        name = str(col)
        seen[name] = seen.get(name, 0) + 1
        unique_cols.append(name if seen[name] == 1 else f"{name}_{seen[name]}")
    output.columns = unique_cols

    samples = [c for c in output.columns if c != "Energy (MeV)"]
    if not samples:
        raise ValueError(f"No numeric sample values were found in '{sheet_name}'.")
    return output, samples

def recognised_parameters(sheets):
    preferred = [p for p in PARAMETER_INFO if p in sheets]
    if preferred:
        return preferred
    excluded = {"", "main", "readme", "composition", "info"}
    return [s for s in sheets if s.strip().lower() not in excluded]

def fmt_num(value):
    try:
        return f"{float(value):,.4g}"
    except Exception:
        return "—"

def make_hero(kicker, title, subtitle):
    st.markdown(
        f'<div class="hero"><div class="eyebrow">{kicker}</div><h1>{title}</h1><p>{subtitle}</p></div>',
        unsafe_allow_html=True,
    )

def card(label, value, description=""):
    st.markdown(
        f'<div class="info-card"><div class="small">{label}</div><div class="big">{value}</div><div class="desc">{description}</div></div>',
        unsafe_allow_html=True,
    )

def build_template():
    """Create a starter workbook matching PLOTNEX's expected table layout."""
    buffer = BytesIO()
    energies = [0.015, 0.02, 0.03, 0.05, 0.1, 0.5, 1.0, 1.5]
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for sheet in ["MAC", "LAC", "HVL"]:
            rows = [["Energy (MeV)", "Source", "Sample A", "Sample B"]]
            rows += [[energy, "", None, None] for energy in energies]
            pd.DataFrame(rows).to_excel(writer, sheet_name=sheet, index=False, header=False)
    return buffer.getvalue()

def parse_limit(value):
    value = str(value).strip()
    if not value:
        return None, False
    try:
        return float(value), False
    except ValueError:
        return None, True

# ----------------------------- SESSION DATA -----------------------------
if "workbook_bytes" not in st.session_state:
    if DEFAULT_WORKBOOK.exists():
        st.session_state.workbook_bytes = DEFAULT_WORKBOOK.read_bytes()
        st.session_state.workbook_name = DEFAULT_WORKBOOK.name
        st.session_state.data_origin = "Bundled sample dataset"
    else:
        st.session_state.workbook_bytes = None
        st.session_state.workbook_name = ""
        st.session_state.data_origin = ""

# ----------------------------- TOP NAVIGATION -----------------------------
PAGES = [
    ("Home", "⌂"),
    ("Dataset Management", "⇧"),
    ("Analysis Dashboard", "▥"),
    ("Data Explorer", "▦"),
    ("Learn & Help", "ⓘ"),
    ("Plans", "★"),
    ("Credits", "♥"),
]
if "active_page" not in st.session_state:
    st.session_state.active_page = "Home"

# Top navigation: text only, with Plans above Credits on the right.
def nav_button(name):
    active = st.session_state.active_page == name
    key = f"topnav_{name.lower().replace(' & ', '_').replace(' ', '_')}"
    if st.button(f"💎 {name}" if name == "Plans" else name, key=key, type="primary" if active else "secondary", use_container_width=True):
        st.session_state.active_page = name
        st.rerun()

brand_col, *nav_cols = st.columns([1.9, .8, 1.3, 1.3, 1.1, 1.1, .9], vertical_alignment="center")
with brand_col:
    logo_file = data_uri("logo.png")
    st.markdown(
        f"<div class='brand-lockup'><img src='{logo_file or LOGO}' alt='Logo'><span><b>PLOTNEX</b><small>RADIATION SHIELDING </small></span></div>",
        unsafe_allow_html=True,
    )
for col, (page_name, _) in zip(nav_cols, PAGES[:5]):
    with col:
        nav_button(page_name)
with nav_cols[5]:
    nav_button("Plans")
    nav_button("Credits")

st.markdown("<div class='topnav-rule'></div>", unsafe_allow_html=True)
page = st.session_state.active_page

# ----------------------------- DATASET STATUS -----------------------------
file_bytes = st.session_state.workbook_bytes
if file_bytes:
    try:
        sheets = get_sheet_names(file_bytes)
        parameters = recognised_parameters(sheets)
    except Exception as exc:
        sheets, parameters = [], []
        st.session_state.workbook_bytes = None
        file_bytes = None
        st.error(f"Unable to read the workbook: {exc}")
else:
    sheets, parameters = [], []

# ----------------------------- HOME -----------------------------
if page == "Home":
    st.markdown(
        """
        <div class="landing-hero">
          <div class="landing-copy">
            <span class="landing-kicker">ATTENUATE · SHIELD · RADIANT </span>
            <div class="landing-title">EXPLORE.<br>COMPARE.<br>UNDERSTAND.</div>
            <div class="landing-subtitle">Radiation shielding analysis, made clearer.</div>
            <div class="landing-description">
              PLOTNEX helps you compare how well different glass samples block radiation. Choose a measurement, pick your samples and read the results on clear, interactive graphs. Use it to explore your own data.
            </div>
          </div>
          <div class="landing-side-art">
            <img src="__PIC__" alt="Radiation passing through a glass shield">
          </div>
        </div>
        """.replace("__PIC__", HERO_PICTURE),
        unsafe_allow_html=True,
    )
    cta1, cta2, spacer = st.columns([1.25, 1.15, 4.2])
    with cta1:
        if st.button("UPLOAD DATASET", type="primary", use_container_width=True, key="home_upload_cta"):
            st.session_state.active_page = "Dataset Management"
            st.rerun()
    with cta2:
        st.markdown(
            "<a class='hero-link-button' href='#home-dashboard-preview'>EXPLORE DASHBOARD</a>",
            unsafe_allow_html=True,
        )

    st.markdown(
        "<div class='section-label'>New here? Start in 3 steps</div>"
        "<div class='steps'>"
        "<div class='step'><span>1</span><b>Choose a parameter</b><p>A way to measure shielding. Try MAC first.</p></div>"
        "<div class='step'><span>2</span><b>Pick glass samples</b><p>Select the glasses you want to compare.</p></div>"
        "<div class='step'><span>3</span><b>Read the graph</b><p>Each line is one glass. Energy rises from left to right.</p></div>"
        "</div>",
        unsafe_allow_html=True,
    )

    # A live dashboard preview sits directly below the landing hero.
    # The Explore Dashboard CTA scrolls here instead of navigating away.
    st.markdown("<div id='home-dashboard-preview'></div>", unsafe_allow_html=True)
    st.markdown(
        "<div class='preview-heading'><span class='landing-kicker'>LIVE DATA PREVIEW</span>"
        "<h2>Explore the dataset.</h2>"
        "<p>Get a quick look at the glass samples and radiation behaviour before opening the full analysis workspace.</p></div>",
        unsafe_allow_html=True,
    )

    if file_bytes and parameters:
        try:
            default_parameter = "MAC" if "MAC" in parameters else parameters[0]
            preview_parameter = st.selectbox(
                "Radiation parameter",
                parameters,
                index=parameters.index(default_parameter),
                format_func=lambda p: f"{p} — {PARAMETER_INFO[p][0]}" if p in PARAMETER_INFO else p,
                key="home_preview_parameter",
            )
            preview, sample_names = load_parameter(file_bytes, preview_parameter)
            preview_samples = st.multiselect(
                "Glass samples to compare",
                sample_names,
                default=sample_names[:min(4, len(sample_names))],
                key="home_preview_samples",
                placeholder="Choose glass samples",
            )

            beginner_tip(preview_parameter)
            info = PARAMETER_INFO.get(preview_parameter, (preview_parameter, "", ""))
            metric_cols = st.columns(3)
            with metric_cols[0]:
                st.metric("Glass samples available", len(sample_names))
            with metric_cols[1]:
                st.metric("Energy data points", len(preview))
            with metric_cols[2]:
                st.metric("Photon energy range", f"{preview['Energy (MeV)'].min():g}–{preview['Energy (MeV)'].max():g} MeV")

            if preview_samples:
                preview_long = preview[["Energy (MeV)"] + preview_samples].melt(
                    id_vars="Energy (MeV)", var_name="Glass sample", value_name="Parameter value"
                ).dropna(subset=["Parameter value"])
                preview_fig = px.line(
                    preview_long,
                    x="Energy (MeV)",
                    y="Parameter value",
                    color="Glass sample",
                    markers=True,
                    color_discrete_sequence=SAMPLE_COLORS,
                    title=f"{preview_parameter} vs Photon Energy",
                    hover_data={"Energy (MeV)":":.5g", "Parameter value":":.5g"},
                )
                preview_fig.update_xaxes(type="log", showgrid=True, gridcolor="rgba(148,163,184,.13)")
                preview_fig.update_layout(
                    template="plotly_white",
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="#FFFFFF",
                    font=dict(family="DM Sans, sans-serif", color="#17201C"),
                    title=dict(x=.01, xanchor="left", font=dict(size=18)),
                    xaxis_title="Photon energy (MeV)",
                    yaxis_title=f"{preview_parameter}" + (f" ({info[1]})" if info[1] else ""),
                    legend_title="Glass sample",
                    legend=dict(orientation="h", yanchor="bottom", y=-.28, xanchor="left", x=0),
                    hovermode="x unified",
                    margin=dict(l=15, r=15, t=55, b=80),
                    height=430,
                )
                preview_fig.update_yaxes(showgrid=True, gridcolor="rgba(148,163,184,.13)")
                st.plotly_chart(preview_fig, use_container_width=True, config={"displaylogo":False})
                pdf_button(preview_fig, "preview_fig")
                st.caption("Preview uses the currently loaded workbook. Open the full Analysis Dashboard for chart settings and detailed comparison.")
            else:
                st.info("Select at least one glass sample to display the preview chart.")

            if st.button("OPEN FULL ANALYSIS WORKSPACE  →", type="primary", key="home_open_full_analysis"):
                st.session_state.active_page = "Analysis Dashboard"
                st.rerun()
        except Exception as exc:
            st.warning(f"The preview could not be generated from this workbook: {exc}")
            st.caption("Open Dataset Management to review the workbook structure.")
    else:
        st.info("Upload an Excel workbook to see a live graph preview here.")
        if st.button("UPLOAD DATASET TO GET STARTED", type="primary", key="home_preview_upload"):
            st.session_state.active_page = "Dataset Management"
            st.rerun()
# ----------------------------- DATASET MANAGEMENT -----------------------------
elif page == "Dataset Management":
    make_hero("WORKSPACE", "Dataset Management", "Upload, check and prepare an Excel workbook before analysis.")
    st.markdown("### 1. Upload an Excel workbook")
    st.write("Supported format: `.xlsx`. Your workbook should contain one worksheet for each radiation parameter.")
    uploaded = st.file_uploader(
        "Choose Excel workbook",
        type=["xlsx"],
        help="Expected parameter layout: photon energy in column A, optional source label in column B, and glass sample names from column C.",
        key="dataset_uploader",
    )
    if uploaded is not None and st.session_state.get("last_upload") != uploaded.file_id:
        new_bytes = uploaded.getvalue()
        try:
            new_sheets = get_sheet_names(new_bytes)
            new_parameters = recognised_parameters(new_sheets)
            if not new_parameters:
                st.error("No parameter worksheets were detected. Check that your workbook contains sheets such as MAC, LAC or HVL.")
            else:
                # Validate at least one parameter worksheet before replacing current data.
                test_df, test_samples = load_parameter(new_bytes, new_parameters[0])
                st.session_state.workbook_bytes = new_bytes
                st.session_state.workbook_name = uploaded.name
                st.session_state.data_origin = "Uploaded by user"
                st.session_state.last_upload = uploaded.file_id
                st.success(f"Workbook loaded successfully: {len(new_parameters)} parameter sheets detected.")
                st.rerun()
        except Exception as exc:
            st.error(f"Could not load this workbook: {exc}")
            st.warning("Check that the selected file is a valid .xlsx workbook and that parameter sheets contain energy values in column A and sample headings from column C.")

    st.download_button(
        "⬇️ Download blank Excel template",
        data=build_template(),
        file_name="plotnex_excel_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.markdown("### 2. Current dataset")
    if file_bytes:
        st.success(f"Currently loaded workbook: **{st.session_state.workbook_name}**")
        st.caption("This is the dataset currently used by Analysis Dashboard and Data Explorer.")
        a, b, c = st.columns(3)
        with a: card("WORKSHEETS", len(sheets), "All sheets in this workbook")
        with b: card("PARAMETER SHEETS", len(parameters), "Recognised analysis worksheets")
        try:
            df0, samples0 = load_parameter(file_bytes, parameters[0])
            with c: card("GLASS SAMPLES", len(samples0), "Detected in the first parameter sheet")
        except Exception:
            with c: card("GLASS SAMPLES", "—", "Could not determine sample count")

        with st.expander("View worksheet list"):
            st.write(", ".join(sheets))
        if st.button("Restore bundled sample dataset"):
            if DEFAULT_WORKBOOK.exists():
                st.session_state.workbook_bytes = DEFAULT_WORKBOOK.read_bytes()
                st.session_state.workbook_name = DEFAULT_WORKBOOK.name
                st.session_state.data_origin = "Bundled sample dataset"
                st.success("Bundled sample dataset restored.")
                st.rerun()
            else:
                st.warning("glass_data.xlsx was not found beside app.py.")
    else:
        st.warning("No dataset is currently loaded. Upload an Excel workbook to begin.")
        st.markdown("**Expected workbook structure**")
        st.code("MAC worksheet\nEnergy (MeV) | Source | Sample A | Sample B\n0.015         | Am-241 | value    | value")
    st.markdown("### 3. Data format checklist")
    st.markdown(
        "- File type must be `.xlsx`.\n"
        "- Each parameter should have its own worksheet (for example MAC, LAC, HVL).\n"
        "- Photon energy values should be in column A.\n"
        "- Glass sample names should appear in the first rows from column C onward.\n"
        "- Numeric sample values should be placed below the sample headings."
    )

# ----------------------------- ANALYSIS DASHBOARD -----------------------------
elif page == "Analysis Dashboard":
    st.markdown("## Analysis Dashboard")
    st.caption("Choose a parameter and glass samples to compare their behaviour across photon energy.")

    if not file_bytes:
        st.warning("No dataset loaded. Open Dataset Management to upload an Excel workbook.")
        st.stop()
    st.caption(f"Working with dataset: {st.session_state.workbook_name}")
    if not parameters:
        st.error("No parameter worksheets are available in this workbook.")
        st.stop()

    # Main controls: keep the two decisions users need most visible.
    control_left, control_right = st.columns([1, 2], vertical_alignment="bottom")
    with control_left:
        selected_parameter = st.selectbox(
            "1. Radiation parameter",
            parameters,
            format_func=lambda p: f"{p} — {PARAMETER_INFO[p][0]}" if p in PARAMETER_INFO else p,
            key="analysis_parameter",
        )

    try:
        preview_df, all_samples = load_parameter(file_bytes, selected_parameter)
    except Exception as exc:
        st.error(f"Could not read '{selected_parameter}': {exc}")
        st.stop()

    with control_right:
        selected_samples = st.multiselect(
            "2. Glass samples",
            options=all_samples,
            default=all_samples,
            help="Select the samples you want to compare.",
            key=f"samples_{selected_parameter}",
            placeholder="Choose glass samples",
        )

    info = PARAMETER_INFO.get(selected_parameter, (selected_parameter, "", ""))
    short_description = info[2]
    unit_text = f" · Unit: {info[1]}" if info[1] else ""
    st.caption(f"**{info[0]}**{unit_text}. {short_description}")
    beginner_tip(selected_parameter)

    # A small status row instead of four large dashboard cards.
    metric_a, metric_b, metric_c = st.columns(3)
    with metric_a:
        st.metric("Samples selected", len(selected_samples))
    with metric_b:
        st.metric("Energy points", len(preview_df))
    with metric_c:
        st.metric(
            "Energy range",
            f"{preview_df['Energy (MeV)'].min():g}–{preview_df['Energy (MeV)'].max():g} MeV",
        )

    if not selected_samples:
        st.info("Select at least one glass sample to display the comparison.")
        st.stop()

    valid_values = preview_df[selected_samples].stack().dropna()
    if valid_values.empty:
        st.warning("No numeric values are available for the selected samples.")
        st.stop()

    chart_data = preview_df[["Energy (MeV)"] + selected_samples].copy()
    long_data = chart_data.melt(
        id_vars="Energy (MeV)", var_name="Glass sample", value_name="Parameter value"
    ).dropna(subset=["Parameter value"])

    # Advanced options are hidden until requested, keeping the main workflow simple.
    with st.expander("⚙️ Advanced graph options", expanded=False):
        opt1, opt2, opt3 = st.columns(3)
        with opt1:
            chart_style = st.selectbox("Chart type", ["Line chart", "Scatter plot"], key="chart_style")
        with opt2:
            logarithmic_x = st.checkbox("Logarithmic energy axis", value=True, key="log_x")
        with opt3:
            logarithmic_y = st.checkbox("Logarithmic value axis", value=False, key="log_y")
        show_markers = st.checkbox("Show data points", value=True, key="show_markers")

    if logarithmic_y and (long_data["Parameter value"] <= 0).any():
        st.warning("Some selected values are zero or negative. These points are omitted on a logarithmic Y-axis.")
        long_data = long_data[long_data["Parameter value"] > 0]

    if long_data.empty:
        st.warning("There are no positive values to display with the current graph settings.")
        st.stop()

    if chart_style == "Line chart":
        fig = px.line(
            long_data, x="Energy (MeV)", y="Parameter value", color="Glass sample",
            markers=show_markers, color_discrete_sequence=SAMPLE_COLORS,
            hover_data={"Energy (MeV)":":.5g", "Parameter value":":.5g"},
        )
    else:
        fig = px.scatter(
            long_data, x="Energy (MeV)", y="Parameter value", color="Glass sample",
            color_discrete_sequence=SAMPLE_COLORS,
            hover_data={"Energy (MeV)":":.5g", "Parameter value":":.5g"},
        )

    if logarithmic_x:
        fig.update_xaxes(type="log")
    if logarithmic_y:
        fig.update_yaxes(type="log")

    fig.update_layout(
        template="plotly_white",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#FFFFFF",
        font=dict(family="DM Sans, sans-serif", color="#17201C"),
        title=dict(
            text=f"{selected_parameter} vs Photon Energy",
            x=.01, xanchor="left", font=dict(size=19)
        ),
        xaxis_title="Photon energy (MeV)",
        yaxis_title=f"{selected_parameter}" + (f" ({info[1]})" if info[1] else ""),
        legend_title="Glass sample",
        legend=dict(orientation="h", yanchor="bottom", y=-.28, xanchor="left", x=0),
        hovermode="x unified",
        margin=dict(l=15, r=15, t=55, b=85),
        height=490,
    )
    fig.update_xaxes(showgrid=True, gridcolor="rgba(148,163,184,.13)", zeroline=False)
    fig.update_yaxes(showgrid=True, gridcolor="rgba(148,163,184,.13)", zeroline=False)
    st.plotly_chart(fig, use_container_width=True, config={"displaylogo":False})
    pdf_button(fig, "fig")

    # ---------------- COMPARATIVE ANALYSIS: HEATMAP ----------------
    st.markdown('<div class="section-label">COMPARATIVE ANALYSIS</div>', unsafe_allow_html=True)
    st.markdown("### Heatmap · Energy vs Glass Samples")
    st.caption(
        "Compare how the selected parameter changes across photon energy and glass samples. "
        "Each cell represents one value from the uploaded workbook."
    )

    heatmap_data = chart_data.set_index("Energy (MeV)")[selected_samples].T
    heatmap_fig = px.imshow(
        heatmap_data,
        x=heatmap_data.columns,
        y=heatmap_data.index,
        aspect="auto",
        color_continuous_scale="Viridis",
        labels={
            "x": "Photon energy (MeV)",
            "y": "Glass sample",
            "color": f"{selected_parameter}" + (f" ({info[1]})" if info[1] else ""),
        },
    )
    heatmap_fig.update_layout(
        template="plotly_white",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#FFFFFF",
        font=dict(family="DM Sans, sans-serif", color="#17201C"),
        margin=dict(l=15, r=15, t=25, b=65),
        height=max(330, min(620, 95 + 34 * len(selected_samples))),
        coloraxis_colorbar=dict(title=selected_parameter, thickness=14),
    )
    heatmap_fig.update_xaxes(type="log", showgrid=False, tickangle=-35)
    heatmap_fig.update_yaxes(showgrid=False, automargin=True)
    st.plotly_chart(heatmap_fig, use_container_width=True, config={"displaylogo":False})
    pdf_button(heatmap_fig, "heatmap_fig")

    # ---------------- MATERIAL VALUE RANKING ----------------
    st.markdown("### Material Ranking · Compare at a Selected Energy")
    st.caption(
        "Rank the selected glass samples by their recorded value at one photon energy. "
        "The chart shows numerical order only; higher values are not automatically better shielding."
    )
    energy_values = sorted(
        pd.to_numeric(preview_df["Energy (MeV)"], errors="coerce").dropna().unique().tolist()
    )
    if energy_values:
        chosen_energy = st.selectbox(
            "Photon energy for ranking (MeV)",
            options=energy_values,
            index=0,
            format_func=lambda value: f"{value:g} MeV",
            key=f"ranking_energy_{selected_parameter}",
        )
        nearest_row = preview_df.loc[
            pd.to_numeric(preview_df["Energy (MeV)"], errors="coerce").sub(chosen_energy).abs().idxmin()
        ]
        ranking_data = pd.DataFrame({
            "Glass sample": selected_samples,
            "Parameter value": [pd.to_numeric(pd.Series([nearest_row[sample]]), errors="coerce").iloc[0] for sample in selected_samples],
        }).dropna(subset=["Parameter value"]).sort_values("Parameter value", ascending=True)

        if not ranking_data.empty:
            ranking_fig = px.bar(
                ranking_data,
                x="Parameter value",
                y="Glass sample",
                orientation="h",
                color="Parameter value",
                color_continuous_scale="Blues",
                text="Parameter value",
                labels={"Parameter value": f"{selected_parameter}" + (f" ({info[1]})" if info[1] else "")},
            )
            ranking_fig.update_traces(texttemplate="%{text:.4g}", textposition="outside", cliponaxis=False)
            ranking_fig.update_layout(
                template="plotly_white",
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="#FFFFFF",
                font=dict(family="DM Sans, sans-serif", color="#17201C"),
                margin=dict(l=15, r=75, t=25, b=55),
                height=max(300, min(560, 105 + 42 * len(ranking_data))),
                coloraxis_showscale=False,
                showlegend=False,
            )
            ranking_fig.update_xaxes(showgrid=True, gridcolor="rgba(148,163,184,.13)", zeroline=False)
            ranking_fig.update_yaxes(showgrid=False, categoryorder="array", categoryarray=ranking_data["Glass sample"].tolist())
            st.plotly_chart(ranking_fig, use_container_width=True, config={"displaylogo":False})
            pdf_button(ranking_fig, "ranking_fig")
            st.caption(f"Ranking based on {selected_parameter} values at {chosen_energy:g} MeV, ordered from lowest to highest.")
        else:
            st.info("No numeric values are available for ranking at this energy.")
    else:
        st.info("No valid photon energy values are available for ranking.")

    # Keep interpretation compact and transparent.
    with st.expander("View quick data summary", expanded=False):
        max_row = long_data.loc[long_data["Parameter value"].idxmax()]
        min_row = long_data.loc[long_data["Parameter value"].idxmin()]
        st.write(
            f"Highest displayed value: **{fmt_num(max_row['Parameter value'])}** "
            f"for **{max_row['Glass sample']}** at **{fmt_num(max_row['Energy (MeV)'])} MeV**."
        )
        st.write(
            f"Lowest displayed value: **{fmt_num(min_row['Parameter value'])}** "
            f"for **{min_row['Glass sample']}** at **{fmt_num(min_row['Energy (MeV)'])} MeV**."
        )
        st.caption(
            f"Summary based on {len(long_data)} numeric observations in the current selection. "
            "These are descriptive statistics, not a scientific ranking."
        )

# ----------------------------- DATA EXPLORER -----------------------------
elif page == "Data Explorer":
    make_hero("DATA WORKSPACE", "Data Explorer", "Inspect the numeric values behind your selected radiation parameter.")
    if not file_bytes:
        st.warning("No dataset loaded yet. Go to Dataset Management to upload an Excel workbook.")
        st.stop()
    st.caption(f"Working with dataset: {st.session_state.workbook_name}")
    if not parameters:
        st.error("No parameter worksheets are available.")
        st.stop()

    p = st.selectbox("Choose parameter worksheet", parameters, key="table_parameter")
    try:
        df, sample_names = load_parameter(file_bytes, p)
    except Exception as exc:
        st.error(f"Could not read worksheet '{p}': {exc}")
        st.stop()

    selected = st.multiselect("Filter glass samples", sample_names, default=sample_names, key=f"table_samples_{p}")
    display_df = df[["Energy (MeV)"] + selected].copy() if selected else df[["Energy (MeV)"]].copy()
    st.metric("Rows displayed", len(display_df))
    st.dataframe(display_df, use_container_width=True, hide_index=True)
    csv_bytes = display_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        "⬇️ Download displayed data (CSV)",
        data=csv_bytes,
        file_name=f"{p}_glass_data.csv",
        mime="text/csv",
        type="primary",
    )
    with st.expander("About this table"):
        desc = PARAMETER_INFO.get(p, (p, "", "No description available."))[2]
        unit = PARAMETER_INFO.get(p, (p, "", ""))[1]
        st.write(desc or "Parameter values from the uploaded workbook.")
        if unit:
            st.caption(f"Reported unit: {unit}")

# ----------------------------- LEARN & HELP -----------------------------
elif page == "Learn & Help":
    make_hero("HELP CENTRE", "Learn & Help", "Understand the platform, the dataset structure and the radiation parameters.")
    st.markdown("### How to use PLOTNEX")
    help_cols = st.columns(3)
    with help_cols[0]:
        card("01 · IMPORT", "Upload", "Open Dataset Management and select a valid .xlsx workbook.")
    with help_cols[1]:
        card("02 · ANALYSE", "Compare", "Open Analysis Dashboard, choose a parameter and select glass samples.")
    with help_cols[2]:
        card("03 · EXPORT", "Download", "Open Data Explorer to inspect and export the displayed data as CSV.")

    st.markdown('<div class="section-label">PARAMETER GLOSSARY</div>', unsafe_allow_html=True)
    for key, (name, unit, description) in PARAMETER_INFO.items():
        with st.expander(f"{key} — {name}" + (f" ({unit})" if unit else "")):
            st.write(description)

    st.markdown("### Excel workbook requirements")
    st.write("PLOTNEX expects a workbook containing parameter worksheets. Each parameter worksheet should have:")
    st.markdown(
        "1. Photon energy values in **column A**.\n"
        "2. An optional source/radiation label in **column B**.\n"
        "3. Glass sample names in the heading row, starting from **column C**.\n"
        "4. Numeric sample values in the rows below the headings."
    )
    st.markdown("### Frequently asked questions")
    with st.expander("Can I upload my own Excel file?"):
        st.write("Yes. Open Dataset Management and upload an .xlsx workbook that follows the expected layout.")
    with st.expander("Why is my graph empty?"):
        st.write("Check that you selected at least one sample and that the selected worksheet contains numeric values.")
    with st.expander("Why are some values missing?"):
        st.write("The table and graph display numeric values available in the selected worksheet. Blank or non-numeric cells are excluded from plotting.")
    with st.expander("Can I export my graph?"):
        st.write('Click "Download graph (PDF)" below a graph. Data Explorer provides CSV export.')

# ----------------------------- PLANS -----------------------------
elif page == "Plans":
    make_hero("PLANS", "Plans", "Everything is free for now.")
    free, pro = st.columns(2)
    with free:
        card("Free", "RM0", "Upload data, compare samples and export CSV.")
    with pro:
        st.markdown(
            "<div class='pro-card'><div>💎 PRO</div><div class='big'>Coming soon</div><div>Extra features will be listed here.</div></div>",
            unsafe_allow_html=True,
        )
        st.link_button("Subscribe RM10/bulan (demo, test mode)", "https://buy.stripe.com/test_4gM6oGdNTdNh8oe6pN0Ny00")

# ----------------------------- CREDITS -----------------------------
elif page == "Credits":
    background = data_uri(CREDITS_BACKGROUND)
    if background:
        st.markdown(
            f"<style>.stApp {{ background: linear-gradient(rgba(247,245,240,.82),rgba(247,245,240,.92)), url('{background}') center/cover fixed; }}</style>",
            unsafe_allow_html=True,
        )
    make_hero("OUR TEAM", "Credits", "The people behind PLOTNEX.")
    for col, member in zip(st.columns(len(TEAM)), TEAM):
        photo = data_uri(member["photo"])
        round_style = "width:120px;height:120px;border-radius:50%;margin:0 auto .7rem;"
        picture = (
            f"<img src='{photo}' alt='' style='{round_style}display:block;object-fit:cover'>"
            if photo else
            f"<div style='{round_style}display:grid;place-items:center;background:#E9DFC3;font-size:2.5rem'>{html.escape(member['name'][:1])}</div>"
        )
        with col:
            st.markdown(
                f"<div class='info-card' style='text-align:center'>{picture}<b>{html.escape(member['name'])}</b><div class='small'>{html.escape(member['role'])}</div></div>",
                unsafe_allow_html=True,
            )

# ----------------------------- FOOTER -----------------------------
st.caption("PLOTNEX · Scientific Data Explorer")
