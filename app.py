import os
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ------------------------------------------------------------------------------
# Konfigurasi Halaman
# ------------------------------------------------------------------------------
st.set_page_config(
    page_title="Executive Sales & Customer Dashboard",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ------------------------------------------------------------------------------
# Styling CSS: Modern BI Executive Layout (PowerBI / Looker Studio Grade)
# ------------------------------------------------------------------------------
st.markdown(
    """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        color: #0F172A;
    }
    .stApp {
        background-color: #F1F5F9;
    }
    .block-container {
        padding-top: 1.25rem !important;
        padding-bottom: 1.5rem !important;
        padding-left: 2rem !important;
        padding-right: 2rem !important;
        max-width: 1480px;
    }

    /* Top Header Banner */
    .exec-header {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
        padding: 18px 24px;
        border-radius: 12px;
        color: #FFFFFF;
        margin-bottom: 14px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.08);
    }
    .exec-title {
        font-size: 1.45rem;
        font-weight: 700;
        letter-spacing: -0.02em;
        margin: 0;
        color: #FFFFFF;
    }
    .exec-sub {
        font-size: 0.84rem;
        color: #94A3B8;
        margin-top: 3px;
    }

    /* Filter Panel */
    .filter-label {
        font-size: 0.72rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #475569;
        margin-bottom: 3px;
    }

    /* KPI Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 15px 18px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        position: relative;
        overflow: hidden;
    }
    .kpi-accent-blue { border-top: 3.5px solid #2563EB; }
    .kpi-accent-teal { border-top: 3.5px solid #0D9488; }
    .kpi-accent-indigo { border-top: 3.5px solid #4F46E5; }
    .kpi-accent-amber { border-top: 3.5px solid #D97706; }
    .kpi-accent-slate { border-top: 3.5px solid #334155; }

    .kpi-head {
        display: flex;
        justify-content: space-between;
        align-items: center;
        font-size: 0.78rem;
        font-weight: 600;
        color: #64748B;
        margin-bottom: 6px;
    }
    .kpi-val {
        font-size: 1.55rem;
        font-weight: 800;
        color: #0F172A;
        letter-spacing: -0.025em;
        line-height: 1.15;
    }
    .kpi-foot {
        display: flex;
        align-items: center;
        gap: 6px;
        font-size: 0.76rem;
        color: #64748B;
        margin-top: 7px;
    }
    .badge-up {
        background-color: #DCFCE7;
        color: #15803D;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 4px;
        font-size: 0.72rem;
    }
    .badge-neutral {
        background-color: #F1F5F9;
        color: #334155;
        font-weight: 600;
        padding: 1px 6px;
        border-radius: 4px;
        font-size: 0.72rem;
    }

    /* Card wrapper for charts */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF;
        border-radius: 10px;
        border: 1px solid #E2E8F0;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
        padding: 10px 14px 6px 14px;
    }

    /* Hide default Streamlit header/footer */
    #MainMenu, footer, header {visibility: hidden;}
</style>
""",
    unsafe_allow_html=True,
)


# ------------------------------------------------------------------------------
# Load Data dari Sheet 'tabel_gabungan' atau CSV
# ------------------------------------------------------------------------------
@st.cache_data
def load_data():
  if os.path.exists("tabel_gabungan.xlsx"):
    xls = pd.ExcelFile("tabel_gabungan.xlsx")
    sheet = (
        "tabel_gabungan"
        if "tabel_gabungan" in xls.sheet_names
        else xls.sheet_names[0]
    )
    d = pd.read_excel("tabel_gabungan.xlsx", sheet_name=sheet)
  elif os.path.exists("tabel_gabungan.csv"):
    d = pd.read_csv("tabel_gabungan.csv")
  else:
    st.error(
        "File 'tabel_gabungan.xlsx' atau 'tabel_gabungan.csv' tidak ditemukan"
        " di direktori kerja."
    )
    st.stop()

  d["Order Date_dt"] = pd.to_datetime(d["Order Date"])
  d["Ship Date_dt"] = pd.to_datetime(d["Ship Date"])
  d["Year"] = d["Order Date_dt"].dt.year
  d["Month"] = d["Order Date_dt"].dt.month
  d["Quarter"] = d["Order Date_dt"].dt.to_period("Q").astype(str)
  d["Ship_Days"] = (d["Ship Date_dt"] - d["Order Date_dt"]).dt.days
  return d


df = load_data()

# ------------------------------------------------------------------------------
# Header & Baris Filter Terstruktur
# ------------------------------------------------------------------------------
st.markdown(
    """
<div class="exec-header">
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div>
            <div class="exec-title">Sales & Customer Performance Dashboard</div>
            <div class="exec-sub">Ringkasan Kinerja Penjualan, Produk &amp; Wilayah · Dataset <b>tabel_gabungan</b> (2014–2017)</div>
        </div>
        <div style="text-align:right; font-size:0.78rem; color:#CBD5E1;">
            Data Analyst Assessment · La Ode Muhammad Aznur Syahfajar
        </div>
    </div>
</div>
""",
    unsafe_allow_html=True,
)

# Baris Filter dengan Label Rapi di Atas Setiap Kontrol
f1, f2, f3, f4 = st.columns([1.2, 1.2, 1.2, 1.2])

years_opt = ["Semua Tahun"] + [
    str(y) for y in sorted(df["Year"].dropna().unique())
]
cats_opt = ["Semua Kategori"] + sorted(df["Category"].dropna().unique().tolist())
segs_opt = ["Semua Segmen"] + sorted(df["Segment"].dropna().unique().tolist())
regs_opt = ["Semua Wilayah"] + sorted(df["Region"].dropna().unique().tolist())

with f1:
  st.markdown('<div class="filter-label">Periode Tahun</div>', unsafe_allow_html=True)
  sel_year = st.selectbox(
      "Periode Tahun", years_opt, label_visibility="collapsed"
  )
with f2:
  st.markdown(
      '<div class="filter-label">Kategori Produk</div>', unsafe_allow_html=True
  )
  sel_cat = st.selectbox(
      "Kategori Produk", cats_opt, label_visibility="collapsed"
  )
with f3:
  st.markdown(
      '<div class="filter-label">Segmen Pelanggan</div>', unsafe_allow_html=True
  )
  sel_seg = st.selectbox(
      "Segmen Pelanggan", segs_opt, label_visibility="collapsed"
  )
with f4:
  st.markdown(
      '<div class="filter-label">Wilayah (Region)</div>', unsafe_allow_html=True
  )
  sel_reg = st.selectbox(
      "Wilayah (Region)", regs_opt, label_visibility="collapsed"
  )

sub = df.copy()
if sel_year != "Semua Tahun":
  sub = sub[sub["Year"] == int(sel_year)]
if sel_cat != "Semua Kategori":
  sub = sub[sub["Category"] == sel_cat]
if sel_seg != "Semua Segmen":
  sub = sub[sub["Segment"] == sel_seg]
if sel_reg != "Semua Wilayah":
  sub = sub[sub["Region"] == sel_reg]

if sub.empty:
  st.warning("Tidak ada data untuk kombinasi filter tersebut.")
  st.stop()

st.write("")

# ------------------------------------------------------------------------------
# Baris 1: 5 KPI Cards dengan Konteks Perbandingan
# ------------------------------------------------------------------------------
rev = sub["Price"].sum()
ords = len(sub)
custs = sub["Customer Name"].nunique()
aov = sub["Price"].mean()
avg_ship = sub["Ship_Days"].mean()

yr_series = sub.groupby("Year")["Price"].sum().sort_index()
if len(yr_series) >= 2 and yr_series.iloc[0] > 0:
  yoy_total = (yr_series.iloc[-1] - yr_series.iloc[0]) / yr_series.iloc[0] * 100
  rev_badge = (
      f'<span class="badge-up">+{yoy_total:.1f}%</span> vs {yr_series.index[0]}'
  )
else:
  share_all = rev / df["Price"].sum() * 100
  rev_badge = (
      f'<span class="badge-neutral">{share_all:.1f}%</span> dari total'
  )

k1, k2, k3, k4, k5 = st.columns(5)

with k1:
  st.markdown(
      f"""
    <div class="kpi-card kpi-accent-blue">
        <div class="kpi-head"><span>TOTAL REVENUE</span></div>
        <div class="kpi-val">{rev/1e6:.2f}M</div>
        <div class="kpi-foot">{rev_badge} · {rev:,.0f}</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

with k2:
  st.markdown(
      f"""
    <div class="kpi-card kpi-accent-indigo">
        <div class="kpi-head"><span>VOLUME TRANSAKSI</span></div>
        <div class="kpi-val">{ords:,}</div>
        <div class="kpi-foot"><span class="badge-neutral">{ords/max(custs,1):.1f}x</span> order / pelanggan</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

with k3:
  st.markdown(
      f"""
    <div class="kpi-card kpi-accent-teal">
        <div class="kpi-head"><span>PELANGGAN AKTIF</span></div>
        <div class="kpi-val">{custs:,}</div>
        <div class="kpi-foot"><span class="badge-neutral">{sub["State"].nunique()}</span> state · {sub["Product ID"].nunique():,} SKU</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

with k4:
  aov_id = f"{aov:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
  min_p = int(sub["Price"].min())
  max_p = int(sub["Price"].max())
  min_id = f"{min_p:,}".replace(",", ".")
  max_id = f"{max_p:,}".replace(",", ".")
  st.markdown(
      f"""
    <div class="kpi-card kpi-accent-amber">
        <div class="kpi-head"><span style="color:#D97706; font-weight:700;">AVG ORDER VALUE</span></div>
        <div class="kpi-val">{aov_id}</div>
        <div class="kpi-foot">Rentang harga {min_id} – {max_id}</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

with k5:
  std_share = (sub["Ship Mode"] == "Standard Class").mean() * 100
  st.markdown(
      f"""
    <div class="kpi-card kpi-accent-slate">
        <div class="kpi-head"><span>RATA-RATA PENGIRIMAN</span></div>
        <div class="kpi-val">{avg_ship:.1f} Hari</div>
        <div class="kpi-foot"><span class="badge-neutral">{std_share:.0f}%</span> Standard Class</div>
    </div>
    """,
      unsafe_allow_html=True,
  )

st.write("")


# ------------------------------------------------------------------------------
# Helper Styling Grafik Plotly
# ------------------------------------------------------------------------------
def polish_chart(fig, title_text, height=275):
  fig.update_layout(
      title=dict(
          text=title_text,
          font=dict(size=13.5, color="#0F172A", family="Inter, sans-serif"),
          x=0,
          y=0.96,
      ),
      paper_bgcolor="#FFFFFF",
      plot_bgcolor="#FFFFFF",
      height=height,
      margin=dict(l=8, r=12, t=42, b=18),
      font=dict(family="Inter, sans-serif", size=11, color="#475569"),
      hoverlabel=dict(bgcolor="#0F172A", font_color="#FFFFFF", font_size=11.5),
  )
  fig.update_xaxes(
      showgrid=False,
      linecolor="#E2E8F0",
      tickfont=dict(size=10.5, color="#64748B"),
  )
  fig.update_yaxes(
      gridcolor="#F1F5F9",
      zeroline=False,
      tickfont=dict(size=10.5, color="#64748B"),
  )
  return fig


# ------------------------------------------------------------------------------
# Baris 2: Tren Kinerja Bulanan/Tahunan + Kontribusi Kategori & Segmen
# ------------------------------------------------------------------------------
row2_c1, row2_c2, row2_c3 = st.columns([1.35, 1.15, 0.95])

with row2_c1:
  with st.container(border=True):
    bln_map = {
        1: "Jan",
        2: "Feb",
        3: "Mar",
        4: "Apr",
        5: "Mei",
        6: "Jun",
        7: "Jul",
        8: "Agu",
        9: "Sep",
        10: "Okt",
        11: "Nov",
        12: "Des",
    }
    mo = (
        sub.groupby("Month", as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Month")
    )
    mo["Bulan"] = mo["Month"].map(bln_map)

    fig_mo = go.Figure()
    fig_mo.add_trace(
        go.Scatter(
            x=mo["Bulan"],
            y=mo["Revenue"] / 1e6,
            mode="lines+markers+text",
            name="Revenue (Juta)",
            line=dict(color="#2563EB", width=2.8),
            marker=dict(
                size=7, color="#2563EB", line=dict(width=1.5, color="#FFFFFF")
            ),
            fill="tozeroy",
            fillcolor="rgba(37, 99, 235, 0.08)",
            text=mo["Revenue"].apply(lambda x: f"{x/1e6:.1f}M"),
            textposition="top center",
            textfont=dict(size=9.5, color="#1E3A8A"),
            customdata=mo["Orders"],
            hovertemplate=(
                "<b>%{x}</b><br>Revenue: %{y:.2f}M<br>Orders:"
                " %{customdata:,}<extra></extra>"
            ),
        )
    )
    polish_chart(
        fig_mo,
        "Tren Musiman Penjualan Bulanan (Revenue & Puncak Q4)",
        height=270,
    )
    fig_mo.update_layout(
        showlegend=False, yaxis=dict(range=[0, max(mo["Revenue"] / 1e6) * 1.24])
    )
    st.plotly_chart(
        fig_mo, use_container_width=True, config={"displayModeBar": False}
    )

with row2_c2:
  with st.container(border=True):
    yr_combo = (
        sub.groupby("Year", as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Year")
    )
    fig_yr = go.Figure()
    fig_yr.add_trace(
        go.Bar(
            x=yr_combo["Year"].astype(str),
            y=yr_combo["Revenue"] / 1e6,
            name="Total Revenue (Juta)",
            marker_color="#1B365D",
            width=0.45,
            text=yr_combo["Revenue"].apply(lambda x: f"<b>{x/1e6:.2f}M</b>"),
            textposition="inside",
            insidetextanchor="middle",
            textfont=dict(size=10.5, color="#FFFFFF"),
            hovertemplate=(
                "<b>Tahun %{x}</b><br>Revenue: %{y:.2f}M<extra></extra>"
            ),
        )
    )
    fig_yr.add_trace(
        go.Scatter(
            x=yr_combo["Year"].astype(str),
            y=yr_combo["Orders"],
            name="Jumlah Transaksi (Orders)",
            yaxis="y2",
            mode="lines+markers+text",
            line=dict(color="#D97706", width=2.5),
            marker=dict(size=7.5, color="#D97706"),
            text=yr_combo["Orders"].apply(lambda x: f"<b>{x:,} ord</b>"),
            textposition="top center",
            textfont=dict(size=10, color="#B45309"),
            hovertemplate="<b>Tahun %{x}</b><br>Orders: %{y:,}<extra></extra>",
        )
    )
    polish_chart(
        fig_yr, "Pertumbuhan Revenue & Volume Transaksi", height=270
    )
    max_rev_m = max(yr_combo["Revenue"] / 1e6) if len(yr_combo) > 0 else 10
    max_ord_v = max(yr_combo["Orders"]) if len(yr_combo) > 0 else 3500
    fig_yr.update_layout(
        showlegend=False,
        yaxis=dict(
            title=dict(
                text="Revenue (Juta)", font=dict(size=10, color="#1B365D")
            ),
            range=[0, max_rev_m * 1.25],
            tickfont=dict(size=9.5, color="#1B365D"),
        ),
        yaxis2=dict(
            title=dict(text="Orders", font=dict(size=10, color="#D97706")),
            overlaying="y",
            side="right",
            showgrid=False,
            range=[0, max_ord_v * 1.32],
            tickfont=dict(size=9.5, color="#D97706"),
        ),
    )
    st.plotly_chart(
        fig_yr, use_container_width=True, config={"displayModeBar": False}
    )

with row2_c3:
  with st.container(border=True):
    seg_df = (
        sub.groupby("Segment", as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Revenue", ascending=False)
    )
    fig_seg = go.Figure(
        go.Pie(
            labels=seg_df["Segment"],
            values=seg_df["Revenue"],
            hole=0.62,
            marker=dict(
                colors=["#0F172A", "#2563EB", "#0D9488"],
                line=dict(color="#FFFFFF", width=2),
            ),
            textinfo="label+percent",
            textfont=dict(size=10.5),
            hovertemplate=(
                "<b>%{label}</b><br>Revenue: %{value:,.0f}<br>Share:"
                " %{percent}<extra></extra>"
            ),
        )
    )
    polish_chart(fig_seg, "Proporsi Segmen Pelanggan", height=270)
    fig_seg.update_layout(
        showlegend=False,
        margin=dict(l=10, r=10, t=42, b=10),
        annotations=[
            dict(
                text=(
                    f"<b>{custs:,}</b><br><span"
                    " style='font-size:10px;color:#64748B'>Pelanggan</span>"
                ),
                x=0.5,
                y=0.5,
                font_size=13,
                showarrow=False,
            )
        ],
    )
    st.plotly_chart(
        fig_seg, use_container_width=True, config={"displayModeBar": False}
    )

# ------------------------------------------------------------------------------
# Baris 3: Top Sub-Kategori + Top State + Ringkasan Wilayah & Ship Mode
# ------------------------------------------------------------------------------
row3_c1, row3_c2, row3_c3 = st.columns([1.2, 1.15, 1.05])

with row3_c1:
  with st.container(border=True):
    top_sub = (
        sub.groupby(["Sub-Category", "Category"], as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Revenue", ascending=False)
        .head(7)
        .sort_values("Revenue", ascending=True)
    )
    fig_sub = px.bar(
        top_sub,
        x=top_sub["Revenue"] / 1e6,
        y="Sub-Category",
        color="Category",
        orientation="h",
        text=top_sub["Revenue"].apply(lambda x: f"{x/1e6:.2f}M"),
        color_discrete_map={
            "Office Supplies": "#1E293B",
            "Furniture": "#0D9488",
            "Technology": "#2563EB",
        },
        custom_data=["Orders"],
    )
    fig_sub.update_traces(
        textposition="outside",
        textfont=dict(size=10),
        hovertemplate=(
            "<b>%{y}</b><br>Revenue: %{x:.2f}M<br>Orders:"
            " %{customdata[0]:,}<extra></extra>"
        ),
    )
    polish_chart(fig_sub, "Top 7 Sub-Kategori Produk", height=265)
    fig_sub.update_layout(
        showlegend=False,
        xaxis=dict(range=[0, max(top_sub["Revenue"] / 1e6) * 1.24], title=""),
        yaxis=dict(title=""),
    )
    st.plotly_chart(
        fig_sub, use_container_width=True, config={"displayModeBar": False}
    )

with row3_c2:
  with st.container(border=True):
    top_st = (
        sub.groupby("State", as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Revenue", ascending=False)
        .head(7)
        .sort_values("Revenue", ascending=True)
    )
    fig_st = go.Figure(
        go.Bar(
            x=top_st["Revenue"] / 1e6,
            y=top_st["State"],
            orientation="h",
            marker_color="#0D9488",
            text=top_st["Revenue"].apply(lambda x: f"{x/1e6:.2f}M"),
            textposition="outside",
            textfont=dict(size=10),
            customdata=top_st["Orders"],
            hovertemplate=(
                "<b>%{y}</b><br>Revenue: %{x:.2f}M<br>Orders:"
                " %{customdata:,}<extra></extra>"
            ),
        )
    )
    polish_chart(fig_st, "Top 7 Negara Bagian (State)", height=265)
    fig_st.update_layout(
        xaxis=dict(range=[0, max(top_st["Revenue"] / 1e6) * 1.24])
    )
    st.plotly_chart(
        fig_st, use_container_width=True, config={"displayModeBar": False}
    )

with row3_c3:
  with st.container(border=True):
    reg_bar = (
        sub.groupby("Region", as_index=False)
        .agg(Revenue=("Price", "sum"), Orders=("Customer ID", "count"))
        .sort_values("Revenue", ascending=True)
    )
    reg_bar["Share_str"] = (reg_bar["Revenue"] / rev * 100).map("{:.1f}%".format)
    reg_bar["Label_str"] = reg_bar.apply(
        lambda r: f"{r['Revenue']/1e6:.2f}M ({r['Share_str']})", axis=1
    )
    fig_reg = go.Figure(
        go.Bar(
            x=reg_bar["Revenue"] / 1e6,
            y=reg_bar["Region"],
            orientation="h",
            marker_color="#2563EB",
            text=reg_bar["Label_str"],
            textposition="outside",
            textfont=dict(size=10),
            customdata=reg_bar["Orders"],
            hovertemplate=(
                "<b>%{y}</b><br>Revenue: %{x:.2f}M<br>Orders:"
                " %{customdata:,}<extra></extra>"
            ),
        )
    )
    polish_chart(fig_reg, "Distribusi Wilayah (Region)", height=265)
    fig_reg.update_layout(
        xaxis=dict(range=[0, max(reg_bar["Revenue"] / 1e6) * 1.38], title=""),
        yaxis=dict(title=""),
    )
    st.plotly_chart(
        fig_reg, use_container_width=True, config={"displayModeBar": False}
    )
