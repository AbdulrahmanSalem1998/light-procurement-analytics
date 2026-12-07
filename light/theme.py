"""Visual theme: Mofarreh Group brand colours, Streamlit CSS and the Plotly chart style.

Only the official Mofarreh Group colour codes (Offset & Digital guide) are used.
Fonts: Poppins for titles and big numbers, Arial for everything else.
"""
from __future__ import annotations

# ── Official palette ───────────────────────────────────────────
# Group / Corporate (master palette)
GREEN   = "#243322"   # Olive Green  – structure, titles, primary series
ORANGE  = "#c57e1f"   # Burnt Orange – the one highlight
KHAKI   = "#889985"   # Khaki        – secondary series
BLACK   = "#0e160c"   # Olive Black  – body text
OR60, OR30 = "#d7b279", "#ebd8bb"   # Burnt Orange 60% / 30%
KH60, KH30 = "#b3beb3", "#d9ded9"   # Khaki 60% / 30%
GR60, GR30 = "#7c857a", "#bdc1bc"   # Olive Green 60% / 30%
GREY       = "#6e706e"              # Olive Black 60%
TINT       = "#eef1ee"              # callout panels / page background tint
# Sector palettes
TEAL, TEAL_DARK = "#61a89c", "#1a4449"          # Engineering & Construction
RED, RED_DARK   = "#d8403f", "#8e1717"          # Supporting Services
IND_ORANGE, NAVY = "#dc8436", "#0d1f37"         # Industrial Sector
SKY_BLUE, PETROL = "#6daabf", "#00303f"         # Real Estate & Asset Management

# Sector → colour, so a sector is recognisable by its colour everywhere
SECTOR_COLORS = {
    "Corporate":                  GREEN,
    "E&C Sector":                 TEAL_DARK,
    "Industrial Sector":          IND_ORANGE,
    "Real Estate Sector":         PETROL,
    "Supporting Services Sector": RED_DARK,
}

# Backwards-compatible names used by app.py
C_PRIMARY   = GREEN
C_SEC       = ORANGE
C_ACCENT    = KHAKI
C_DARK      = BLACK
C_DARK2     = GREEN
C_MID       = GREEN
C_LIGHT     = KH30
C_MUTED     = KHAKI
C_MUTED2    = KH60
C_BG        = TINT
C_CARD      = "#ffffff"

# Sequential scale (low -> high) and categorical series, official codes only
BRAND_SCALE = [KH30, KH60, KHAKI, GREEN]
PIE_COLORS  = [GREEN, ORANGE, KHAKI, TEAL, TEAL_DARK, IND_ORANGE, SKY_BLUE, RED_DARK]

# ── Streamlit CSS (injected once by app.py) ───────────────────
CSS = f"""
<style>
  @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@500;600;700&display=swap');

  html, body, [class*="css"] {{ font-family: Arial, Helvetica, sans-serif; color: {BLACK}; }}
  h1, h2, h3, .section-title, .step-title, [data-testid="stMetricValue"] {{
      font-family: 'Poppins', Arial, sans-serif;
  }}
  .stApp {{ background: {TINT} !important; }}

  /* ── Sidebar ── */
  [data-testid="stSidebar"] {{
      background: {GREEN} !important;
      border-right: 3px solid {ORANGE};
  }}
  [data-testid="stSidebar"] * {{ color: {KH30} !important; }}
  [data-testid="stSidebar"] h1,
  [data-testid="stSidebar"] h2,
  [data-testid="stSidebar"] h3 {{ color: #fff !important; font-family: 'Poppins', Arial, sans-serif; }}
  [data-testid="stSidebar"] [data-baseweb="select"] > div {{
      background: rgba(255,255,255,0.08) !important;
      border: 1px solid {GR60} !important;
      border-radius: 8px;
  }}
  [data-testid="stSidebar"] [data-baseweb="tag"] {{ background: {ORANGE} !important; }}
  [data-testid="stSidebar"] [data-baseweb="tag"] * {{ color: #fff !important; }}
  [data-testid="stSidebar"] hr {{ border-color: {GR60} !important; }}

  /* ── Header ── */
  .app-header {{
      background: {GREEN};
      padding: 24px 36px;
      border-radius: 12px;
      margin-bottom: 28px;
      display: flex;
      align-items: center;
      gap: 20px;
      border-bottom: 4px solid {ORANGE};
      box-shadow: 0 4px 18px rgba(14,22,12,0.18);
  }}
  .app-header .header-text h1 {{
      color: #ffffff;
      margin: 0;
      font-size: 2rem;
      font-weight: 700;
      letter-spacing: -0.3px;
  }}
  .app-header .header-text p {{
      color: {OR60};
      margin: 6px 0 0 0;
      font-size: 0.88rem;
      font-weight: 400;
      letter-spacing: 0.3px;
  }}
  .avatar {{
      width: 52px; height: 52px;
      display: flex; align-items: center; justify-content: center;
      font-size: 2.2rem;
      color: {ORANGE};
      flex-shrink: 0;
      line-height: 1;
  }}

  /* ── KPI Cards ── */
  [data-testid="stMetric"] {{
      background: {C_CARD} !important;
      border: 1px solid {KH30} !important;
      border-top: 4px solid {ORANGE} !important;
      border-radius: 10px !important;
      padding: 18px 22px !important;
      box-shadow: 0 2px 10px rgba(14,22,12,0.06) !important;
      transition: box-shadow 0.2s ease !important;
  }}
  [data-testid="stMetric"]:hover {{
      box-shadow: 0 6px 20px rgba(14,22,12,0.14) !important;
  }}
  [data-testid="stMetricLabel"] {{
      color: {GREY} !important;
      font-size: 0.72rem !important;
      font-weight: 600 !important;
      text-transform: uppercase;
      letter-spacing: 0.8px;
  }}
  [data-testid="stMetricValue"] {{
      color: {GREEN} !important;
      font-size: 1.65rem !important;
      font-weight: 700 !important;
  }}

  /* ── Tabs ── */
  .stTabs [data-baseweb="tab-list"] {{
      background: {GREEN};
      border-radius: 10px 10px 0 0;
      padding: 8px 12px 0 12px;
      gap: 6px;
  }}
  .stTabs [data-baseweb="tab"] {{
      color: {KH60} !important;
      background: transparent !important;
      border-radius: 8px 8px 0 0;
      padding: 10px 28px;
      font-weight: 600;
      font-size: 0.9rem;
      border: none !important;
      transition: all 0.2s;
  }}
  .stTabs [aria-selected="true"] {{
      background: {ORANGE} !important;
      color: #fff !important;
  }}
  .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display: none; }}
  .stTabs [data-baseweb="tab-panel"] {{
      background: {TINT};
      border: 1px solid {KH30};
      border-top: none;
      border-radius: 0 0 10px 10px;
      padding: 28px 24px;
  }}

  /* ── Section title ── */
  .section-card {{
      background: {C_CARD};
      border: 1px solid {KH30};
      border-radius: 10px;
      padding: 20px 24px;
      margin-bottom: 20px;
      box-shadow: 0 2px 10px rgba(14,22,12,0.05);
  }}
  .section-title {{
      font-size: 0.82rem;
      font-weight: 600;
      color: {GREEN};
      text-transform: uppercase;
      letter-spacing: 1px;
      margin-bottom: 16px;
      padding-bottom: 10px;
      border-bottom: 2px solid {ORANGE};
  }}

  /* ── Step cards ── */
  .step-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(280px, 1fr));
      gap: 12px;
      margin-bottom: 20px;
  }}
  .step-item {{
      background: {C_CARD};
      border: 1px solid {KH30};
      border-left: 4px solid {GREEN};
      border-radius: 8px;
      padding: 14px 18px;
      display: flex;
      align-items: flex-start;
      gap: 12px;
      font-size: 0.875rem;
      color: {BLACK};
      box-shadow: 0 1px 6px rgba(14,22,12,0.05);
      transition: all 0.2s;
  }}
  .step-item:hover {{
      border-left-color: {ORANGE};
      box-shadow: 0 4px 14px rgba(14,22,12,0.12);
  }}
  .step-icon {{ font-size: 1.1rem; flex-shrink: 0; margin-top: 1px; }}
  .step-title {{ font-weight: 600; color: {GREEN}; display: block; margin-bottom: 3px; }}
  .step-desc  {{ color: {GREY}; font-size: 0.8rem; line-height: 1.4; }}

  /* ── Buttons ── */
  .stDownloadButton > button, .stButton > button {{
      background: {ORANGE} !important;
      color: white !important;
      border: none !important;
      border-radius: 8px !important;
      font-weight: 600 !important;
      padding: 12px 24px !important;
      font-size: 0.95rem !important;
      transition: background 0.2s !important;
  }}
  .stDownloadButton > button:hover, .stButton > button:hover {{
      background: {GREEN} !important;
      color: #fff !important;
  }}

  /* ── File uploader ── */
  [data-testid="stFileUploader"] {{
      background: {C_CARD};
      border: 2px dashed {KHAKI};
      border-radius: 10px;
      padding: 8px;
      transition: all 0.2s;
  }}
  [data-testid="stFileUploader"]:hover {{
      border-color: {ORANGE};
      background: {OR30};
  }}

  /* ── Expander ── */
  [data-testid="stExpander"] {{
      background: {C_CARD} !important;
      border: 1px solid {KH30} !important;
      border-radius: 10px !important;
  }}

  /* ── Widgets: brand colour for tags, sliders and focus (replaces Streamlit's default red) ── */
  [data-baseweb="tag"] {{ background: {ORANGE} !important; }}
  [data-baseweb="tag"] * {{ color: #fff !important; }}
  [data-testid="stSlider"] [role="slider"] {{ background: {ORANGE} !important; }}
  [data-baseweb="select"] > div:focus-within, input:focus {{ border-color: {ORANGE} !important; }}

  /* ── Divider ── */
  hr {{ border-color: {KH30} !important; margin: 24px 0; }}

  /* ── Alert ── */
  [data-testid="stAlert"] {{ border-radius: 8px !important; }}
</style>
"""

def style_fig(fig):
    fig.update_layout(
        paper_bgcolor=C_CARD, plot_bgcolor=C_CARD,
        font=dict(family="Arial", size=12, color=GREY),
        title_font=dict(family="Poppins, Arial", size=14, color=GREEN, weight=600),
        colorway=PIE_COLORS,
        legend=dict(bgcolor=C_CARD, bordercolor=KH30, borderwidth=1,
                    font=dict(size=11)),
        margin=dict(t=48, b=20, l=8, r=8),
        hoverlabel=dict(bgcolor=GREEN, font_color="#fff",
                        font_family="Arial", bordercolor=ORANGE),
    )
    fig.update_xaxes(gridcolor=KH30, linecolor=KH30, tickfont=dict(size=11))
    fig.update_yaxes(gridcolor=KH30, linecolor=KH30, tickfont=dict(size=11))
    return fig
