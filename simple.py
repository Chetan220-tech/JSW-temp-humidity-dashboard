"""
Shift-wise Temperature & Humidity Dashboard  (v3 - ONE website)
----------------------------------------------------------------
Run:  streamlit run adimin_py.py

Shifts: A = 07:00 AM-03:00 PM | B = 03:00 PM-11:00 PM | C = 11:00 PM-07:00 AM (next day)
Input : Excel (.xlsx/.xls/.xlsm) or CSV - upload it in the sidebar.
Output: Dashboard for ONE selected shift date + export to Excel, PDF, Web page, PowerPoint.

One website for everybody:
  * Upload button -> enter dashboard name(s) -> confirm the name(s) -> Upload (Watchlist, and/or History).
  * Files uploaded together go into ONE Watchlist item; opening it shows a dropdown to pick the dashboard.
  * Watchlist is a hash-linked chain: uploads AND openings are blocks that record the system used
    (device, OS, browser, IP). Visitors see a hidden IP; the admin sees everything. History is not logged.
  * History   : admin menu. Delete one item or clear ALL history (Watchlist is never touched).
  * Watchlist : visible on every device. Delete one dashboard or clear ALL watchlist
                (History is never touched).
  * Optional setting ADMIN_PASSWORD: if set, visitors can only view; admin can upload / delete / clear.
"""
import io
import os
import json
import base64
import hashlib
import re
import uuid
import threading
from html import escape as esc
import datetime as dt
from dataclasses import dataclass
from string import Template

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

SHIFT_INFO = {"A": ("1st shift", 0), "B": ("2nd shift", 8), "C": ("3rd shift", 16)}   # name, hours after 07:00
COLORS = {"A": "#2E86DE", "B": "#F39C12", "C": "#8E44AD"}
METRICS = [("Temperature", "Temp", "°C", "🌡️"), ("Humidity", "Humidity", "%RH", "💧")]

THEMES = {
    "Light": dict(bg="#F4F6FA", card="#FFFFFF", text="#1F2937", muted="#64748B", border="#E2E8F0", grid="#EEF1F5",
                  accent="#2563EB", sidebar="#FFFFFF", input="#FFFFFF", soft="#F1F5F9", thbg="#1E293B",
                  h1="#1E3A8A", h2="#2563EB", max="#DC2626", min="#2563EB", shade=0.07, scheme="light",
                  hdr_t="#FDE68A", hdr_s="#BAE6FD", thtx="#FDE68A", bar_max="#F97316", bar_min="#14B8A6"),
    "Dark": dict(bg="#0B1220", card="#172033", text="#E5E7EB", muted="#94A3B8", border="#2B3A55", grid="#26324A",
                 accent="#60A5FA", sidebar="#0F172A", input="#0B1220", soft="#0F172A", thbg="#334155",
                 h1="#0F172A", h2="#1D4ED8", max="#F87171", min="#60A5FA", shade=0.14, scheme="dark",
                 hdr_t="#FDE68A", hdr_s="#BAE6FD", thtx="#FDE68A", bar_max="#FB923C", bar_min="#2DD4BF"),
}

# Plotly toolbar: zoom, pan, zoom in/out, autoscale, reset axes, download PNG - always visible
PLOT_CFG = {"displayModeBar": True, "displaylogo": False, "scrollZoom": True, "responsive": True,
            "doubleClick": "reset+autosize", "toImageButtonOptions": {"format": "png", "scale": 2}}


def fmt_dt(x):      # 2026-12-07 07:00:00
    return x.strftime("%Y-%m-%d %H:%M:%S")


def fmt_t(x):       # 2026-12-07 10:32:00
    return x.strftime("%Y-%m-%d %H:%M:%S")


# ----------------------------------------------------------------------------
# 1. LOAD + CLEAN
# ----------------------------------------------------------------------------
def _is_header(text: str) -> bool:
    t = text.lower()
    return "time" in t and "temp" in t and "humid" in t


def load_data(src, name=None) -> pd.DataFrame:
    name = (name or str(src)).lower()
    if name.endswith((".csv", ".txt")):
        raw = src.read() if hasattr(src, "read") else open(src, "rb").read()
        lines = raw.decode("utf-8-sig", errors="ignore").splitlines()
        idx = next((i for i, l in enumerate(lines) if _is_header(l)), None)
        if idx is None:
            raise ValueError("Could not find a header row with Time / Temperature / Humidity.")
        df = pd.read_csv(io.StringIO("\n".join(lines[idx:])))
    else:
        df = None
        for _, raw in pd.read_excel(src, sheet_name=None, header=None).items():
            for i in range(min(len(raw), 200)):
                if _is_header(" ".join(map(str, raw.iloc[i].tolist()))):
                    df = raw.iloc[i + 1:].copy()
                    df.columns = [str(c) for c in raw.iloc[i]]
                    break
            if df is not None:
                break
        if df is None:
            raise ValueError("Could not find a header row with Time / Temperature / Humidity.")
    cols = {}
    for c in df.columns:
        lc = str(c).lower()
        if "time" in lc and "Time" not in cols:
            cols["Time"] = c
        elif "temp" in lc and "Temperature" not in cols:
            cols["Temperature"] = c
        elif "humid" in lc and "Humidity" not in cols:
            cols["Humidity"] = c
    df = df[[cols["Time"], cols["Temperature"], cols["Humidity"]]].copy()
    df.columns = ["Time", "Temperature", "Humidity"]
    df["Time"] = pd.to_datetime(df["Time"], errors="coerce")
    df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
    df["Humidity"] = pd.to_numeric(df["Humidity"], errors="coerce")
    df = df.dropna().sort_values("Time").reset_index(drop=True)
    if df.empty:
        raise ValueError("No valid data rows found.")
    return df


# ----------------------------------------------------------------------------
# 2. SHIFT LOGIC + STATISTICS
# ----------------------------------------------------------------------------
def add_shift(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    h = df["Time"].dt.hour
    df["Shift"] = np.select([(h >= 7) & (h < 15), (h >= 15) & (h < 23)], ["A", "B"], "C")
    df["Shift Date"] = (df["Time"] - pd.Timedelta(hours=7)).dt.date   # 00:00-06:59 -> previous day's shift C
    return df


def shift_window(d, s):
    start = dt.datetime.combine(d, dt.time(7)) + dt.timedelta(hours=SHIFT_INFO[s][1])
    return start, start + dt.timedelta(hours=8)


def summarize_day(df, d, interval) -> pd.DataFrame:
    rows = []
    tol = interval * 1.5
    for s in "ABC":
        g = df[df["Shift"] == s]
        if g.empty:
            continue
        a, b = shift_window(d, s)
        r = {"Shift Date": d, "Shift": s, "Shift Start": a, "Shift End": b, "First Reading": g["Time"].min(),
             "Last Reading": g["Time"].max(), "Readings": len(g)}
        r["Status"] = "Complete" if (r["First Reading"] - a <= tol and b - r["Last Reading"] <= tol) else "Partial data"
        for col, lab, _, _ in METRICS:
            for kind, v in (("Max", g[col].max()), ("Min", g[col].min())):
                ts = g.loc[g[col] == v, "Time"]
                r[f"{lab} {kind}"] = v
                r[f"{lab} {kind} At"] = ts.iloc[0]
                r[f"{lab} {kind} More"] = len(ts) - 1
                r[f"{lab} {kind} All"] = ", ".join(fmt_t(x) for x in ts)
        rows.append(r)
    return pd.DataFrame(rows)


def rows_for(summ, lab):
    head = ["Date", "Shift", "Shift start", "Shift end", "Max", "Max at", "Min", "Min at"]
    rows = []
    for _, r in summ.iterrows():
        def at(k):
            n = r[f"{lab} {k} More"]
            return fmt_t(r[f"{lab} {k} At"]) + (f" (+{n} more)" if n else "")
        rows.append([f"{r['Shift Date']:%Y-%m-%d}", f"Shift {r['Shift']}", fmt_dt(r["Shift Start"]), fmt_dt(r["Shift End"]),
                     r[f"{lab} Max"], at("Max"), r[f"{lab} Min"], at("Min")])
    return head, rows


# ----------------------------------------------------------------------------
# 3. STYLE (CSS, cards, tables)
# ----------------------------------------------------------------------------
CONTENT_CSS = Template("""
.hdr{background:linear-gradient(135deg,$h1,$h2);padding:18px 24px;border-radius:14px;margin-bottom:18px}
.hdr .ht{margin:0;font-size:24px;font-weight:700;color:$hdr_t !important}
.hdr .hs{margin:4px 0 0;font-size:14px;color:$hdr_s !important}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(290px,1fr));gap:16px;margin-bottom:18px}
.card{background:$card;border:1px solid $border;border-top:5px solid var(--c);border-radius:14px;padding:16px 18px;box-shadow:0 2px 10px rgba(0,0,0,.08)}
.ch{display:flex;align-items:center;gap:10px;margin-bottom:12px}
.badge{width:40px;height:40px;border-radius:10px;background:var(--c);color:#fff !important;font-weight:800;font-size:20px;display:flex;align-items:center;justify-content:center}
.ct{font-weight:700;font-size:17px;color:$text !important}
.cs{font-size:12px;color:$muted !important}
.tag{margin-left:auto;font-size:11px;font-weight:600;padding:3px 9px;border-radius:99px;border:1px solid}
.ok{color:#16A34A !important;border-color:#16A34A}
.warn{color:#D97706 !important;border-color:#D97706}
.win{display:grid;grid-template-columns:1fr 1fr;gap:10px;background:$soft;border-radius:10px;padding:10px 12px;margin-bottom:10px}
.lbl{font-size:10px;letter-spacing:.08em;color:$muted !important;text-transform:uppercase;font-weight:600}
.val{font-weight:600;font-size:13px;color:$text !important}
.mt{font-size:12px;font-weight:700;margin:12px 0 6px;color:$muted !important;text-transform:uppercase;letter-spacing:.05em}
.mm{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.box{border-radius:10px;padding:10px 12px;border:1px solid $border;background:$card}
.box.mx{border-left:5px solid $max}
.box.mn{border-left:5px solid $min}
.big{font-size:26px;font-weight:800;line-height:1.15;color:$text !important}
.big small{font-size:13px;font-weight:600;color:$muted !important}
.sub{font-size:12px;color:$muted !important;margin-top:2px}
.more{text-decoration:underline dotted;cursor:help}
.foot{font-size:11px;color:$muted !important;margin-top:12px;border-top:1px solid $border;padding-top:8px}
.dinfo{background:$soft;border:1px solid $border;border-radius:10px;padding:10px 12px;margin-bottom:8px}
.dinfo .val{margin-bottom:6px}
.dlsub{text-align:center;font-size:12px;margin-top:6px;color:$muted !important}
.rng{background:$soft;border:1px solid $border;border-radius:10px;padding:10px 12px;font-size:13px;line-height:1.7}
.rng b{color:$text !important}
.card.cp{padding:12px 14px}
.card.cp .ch{margin-bottom:4px}
.card.cp .badge{width:32px;height:32px;font-size:16px}
.card.cp .ct{font-size:15px}
.card.cp .mt{margin:8px 0 4px}
.card.cp .box{padding:6px 10px}
.card.cp .big{font-size:21px}
.card.cp .sub{font-size:11px}
.blk{background:$card;border:1px solid $border;border-left:6px solid var(--c);border-radius:12px;padding:10px 14px;margin:8px 0}
.blk .bt{font-weight:700;font-size:14px;color:$text !important}
.blk .bs{font-size:12px;color:$muted !important;margin-top:2px}
.hash{font-family:Consolas,monospace;font-size:11px;color:$muted !important;word-break:break-all}
.chain{display:inline-block;padding:4px 12px;border-radius:99px;font-size:13px;font-weight:600;border:1px solid}
.sec.dt{margin-top:22px;border-left:5px solid $accent;padding-left:10px}
.sec{font-size:18px;font-weight:700;margin:14px 0 8px;color:$text !important}
.tw{overflow:auto;max-height:520px;border:1px solid $border;border-radius:10px;margin-bottom:14px}
table.t{border-collapse:collapse;width:100%;font-size:13px;background:$card}
table.t th{position:sticky;top:0;background:$thbg;color:$thtx !important;padding:9px 10px;text-align:center;white-space:nowrap}
table.t td{padding:7px 10px;border-bottom:1px solid $border;text-align:center;white-space:nowrap;color:$text !important}
table.t tr:nth-child(even) td{background:$soft}
""")

APP_CSS = Template("""
:root{color-scheme:$scheme}
html,body,.stApp,[data-testid="stApp"],[data-testid="stAppViewContainer"],[data-testid="stMain"],
[data-testid="stMainBlockContainer"],[data-testid="stBottom"],[data-testid="stBottomBlockContainer"]{background:$bg !important}
[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"],[data-testid="stStatusWidget"]{background:$bg !important}
[data-testid="stHeader"] *,[data-testid="stToolbar"] *{color:$text !important}
.block-container{padding-top:2.5rem;max-width:1400px}
[data-testid="stSidebar"],[data-testid="stSidebarContent"],[data-testid="stSidebarHeader"],
[data-testid="stSidebarUserContent"]{background:$sidebar !important}
[data-testid="stSidebar"]{border-right:1px solid $border}
section[data-testid="stSidebar"]{min-width:330px}
[data-testid="stSidebar"] *{color:$text}
.stApp p,.stApp label,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp [data-testid="stCaptionContainer"]{color:$text}
[data-testid="stCaptionContainer"] *{color:$muted !important}
input{background:$input !important;color:$text !important}
div[data-baseweb="input"],div[data-baseweb="input"]>div{background:$input !important}
[data-testid="stSelectbox"] div{background-color:$input !important;color:$text !important}
[data-testid="stSelectbox"] [data-baseweb="select"]>div{border:1px solid $border !important;border-radius:8px}
[data-testid="stSelectbox"] svg{fill:$text !important}
[data-testid="stSelectbox"] input{-webkit-text-fill-color:$text !important}
[data-testid="stSelectboxVirtualDropdown"]{background:$card !important;border:1px solid $border;border-radius:10px;box-shadow:0 8px 24px rgba(0,0,0,.35)}
[data-testid="stSelectboxVirtualDropdown"] [role="option"],[data-testid="stSelectboxVirtualDropdown"] [role="option"] *{color:$text !important;background:transparent !important}
[data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover,[data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"],
[data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"]{background:$soft !important}
div[data-baseweb="popover"],div[data-baseweb="popover"]>div,div[data-baseweb="menu"],ul[role="listbox"]{background:$card !important;color:$text !important}
li[role="option"]{background:$card !important;color:$text !important}
li[role="option"]:hover,li[role="option"][aria-selected="true"]{background:$soft !important}
[data-testid="stFileUploaderDropzone"]{background:$input !important;border:1px dashed $border}
[data-testid="stFileUploaderDropzone"] *{color:$text !important}
[data-testid="stFileUploaderDropzone"] button{background:$card !important;border:1px solid $border}
[data-testid="stFileChip"],[data-testid="stFileChip"] *{background:$card !important;color:$text !important}
[data-testid="stFileUploader"] small,[data-testid="stFileUploaderFile"] *{color:$muted !important}
div[data-baseweb="tab-list"]{background:transparent !important;gap:6px}
div[data-baseweb="tab-border"]{background:$border !important}
button[data-baseweb="tab"]{background:transparent !important}
button[data-baseweb="tab"] p{color:$muted !important;font-weight:600}
button[data-baseweb="tab"][aria-selected="true"] p{color:$accent !important}
[data-testid="stPlotlyChart"]{background:$card !important;border:1px solid $border;border-radius:12px;overflow:hidden}
[data-testid="stAlert"],[data-testid="stAlertContainer"],[data-testid="stAlert"]>div,[data-testid="stAlertContainer"]>div,[data-testid="stNotification"]{background:$soft !important;background-color:$soft !important;color:$text !important}
[data-testid="stAlert"]{border:1px solid $border;border-left:5px solid $accent;border-radius:10px}
[data-testid="stAlert"] *,[data-testid="stAlertContainer"] *{color:$text !important}
[data-testid="stAlert"] svg{fill:$accent !important}
[data-testid="stExpander"]{background:$card !important;border:1px solid $border !important;border-radius:10px;overflow:hidden}
[data-testid="stExpander"] details,[data-testid="stExpander"] summary{background:$card !important;color:$text !important}
[data-testid="stExpander"] summary *{color:$text !important;font-weight:600}
[data-testid="stExpander"] summary:hover{background:$soft !important}
[data-testid="stExpander"] summary svg{fill:$text !important;color:$text !important}
[data-testid="stExpanderDetails"]{background:$card !important;color:$text !important}
.stButton button,button[data-testid="stBaseButton-secondary"]{background:$card !important;color:$text !important;border:1px solid $border !important;border-radius:10px;font-weight:600;transition:border-color .15s,background .15s,transform .15s}
.stButton button *,button[data-testid="stBaseButton-secondary"] *{color:$text !important}
.stButton button:hover,button[data-testid="stBaseButton-secondary"]:hover{border-color:$accent !important;background:$soft !important;transform:translateY(-1px)}
.stButton button:hover *{color:$accent !important}
.stButton button:disabled{opacity:.45;cursor:not-allowed}
.stButton button:disabled:hover{border-color:$border !important;background:$card !important;transform:none}
.st-key-dl_x,.st-key-dl_p,.st-key-dl_h,.st-key-dl_o,[data-testid="stDownloadButton"],.stDownloadButton{width:100% !important;max-width:100% !important}
.stDownloadButton button{width:100%;height:58px;border:0 !important;border-radius:12px;color:#fff;
 box-shadow:0 3px 10px rgba(0,0,0,.20);transition:transform .15s,box-shadow .15s,filter .15s}
.stDownloadButton button:hover{transform:translateY(-2px);box-shadow:0 8px 18px rgba(0,0,0,.30);filter:brightness(1.1)}
.stDownloadButton button *{color:#fff !important;font-size:15px !important;font-weight:700 !important}
.st-key-dl_x button{background:linear-gradient(135deg,#166534,#22C55E) !important}
.st-key-dl_p button{background:linear-gradient(135deg,#991B1B,#EF4444) !important}
.st-key-dl_h button{background:linear-gradient(135deg,#1E40AF,#3B82F6) !important}
.st-key-dl_o button{background:linear-gradient(135deg,#9A3412,#F97316) !important}
.st-key-publish button,.st-key-next_name button,.st-key-confirm_pub button{background:linear-gradient(135deg,#166534,#22C55E) !important;border:0 !important;width:100%;height:48px;border-radius:10px;box-shadow:0 3px 10px rgba(0,0,0,.2)}
.st-key-publish button *,.st-key-next_name button *,.st-key-confirm_pub button *{color:#fff !important;font-weight:700 !important}
[data-testid="stSidebar"] .st-key-publish,[data-testid="stSidebar"] .st-key-next_name,[data-testid="stSidebar"] .st-key-confirm_pub,[data-testid="stSidebar"] .st-key-back_pub,[data-testid="stSidebar"] .st-key-cancel_pub{width:100% !important;margin:6px 0 10px}
[data-testid="stSidebar"] .st-key-publish button,[data-testid="stSidebar"] .st-key-next_name button,[data-testid="stSidebar"] .st-key-confirm_pub button,[data-testid="stSidebar"] .st-key-back_pub button,[data-testid="stSidebar"] .st-key-cancel_pub button{width:100% !important;white-space:nowrap;display:flex;align-items:center;justify-content:center}
.st-key-back_pub button,.st-key-cancel_pub button{height:44px;border-radius:10px;background:$card !important;border:1px solid $border !important}
.st-key-back_pub button *,.st-key-cancel_pub button *{color:$text !important;font-weight:600 !important}
""")

def css_for(theme, with_app=True):
    th = THEMES[theme]
    return (APP_CSS.substitute(th) if with_app else "") + CONTENT_CSS.substitute(th)


def html_table(head, rows):
    h = "".join(f"<th>{c}</th>" for c in head)
    b = "".join("<tr>" + "".join(f"<td>{v}</td>" for v in r) + "</tr>" for r in rows)
    return f'<div class="tw"><table class="t"><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table></div>'


def header_html(d, name, n, rng=""):
    return (f'<div class="hdr"><div class="ht">🌡️ Shift-wise Temperature &amp; Humidity Report</div>'
            f'<div class="hs">Shift date: <b>{d.strftime("%A, %Y-%m-%d")}</b> &nbsp;•&nbsp; File: {name} '
            f'&nbsp;•&nbsp; {n} readings{rng}</div></div>')


def _box(r, lab, kind, unit):
    n = r[f"{lab} {kind} More"]
    more = f' <span class="more" title="{r[f"{lab} {kind} All"]}">+{n} more</span>' if n else ""
    return (f'<div class="box {"mx" if kind == "Max" else "mn"}"><div class="lbl">{kind.upper()}IMUM</div>'
            f'<div class="big">{r[f"{lab} {kind}"]:g}<small> {unit}</small></div>'
            f'<div class="sub">⏱ {fmt_t(r[f"{lab} {kind} At"])}{more}</div></div>')


def cards_html(summ, compact=False):
    out = []
    for _, r in summ.iterrows():
        s = r["Shift"]
        cls = "ok" if (r["Status"] == "Complete" or "date(s)" in r["Status"]) else "warn"
        blocks = "".join(f'<div class="mt">{ic} {col} ({unit})</div><div class="mm">{_box(r, lab, "Max", unit)}'
                         f'{_box(r, lab, "Min", unit)}</div>' for col, lab, unit, ic in METRICS)
        if compact:
            out.append(
                f'<div class="card cp" style="--c:{COLORS[s]}"><div class="ch"><div class="badge">{s}</div>'
                f'<div><div class="ct">Shift {s}</div><div class="cs">{r["Shift Start"]:%H:%M} - {r["Shift End"]:%H:%M}'
                f' &nbsp;•&nbsp; {r["Readings"]} readings</div></div>'
                f'<span class="tag {cls}">{r["Status"]}</span></div>{blocks}</div>')
            continue
        out.append(
            f'<div class="card" style="--c:{COLORS[s]}"><div class="ch"><div class="badge">{s}</div>'
            f'<div><div class="ct">Shift {s}</div><div class="cs">{SHIFT_INFO[s][0]}</div></div>'
            f'<span class="tag {cls}">{r["Status"]}</span></div>'
            f'<div class="win"><div><div class="lbl">Shift start</div><div class="val">{fmt_dt(r["Shift Start"])}</div></div>'
            f'<div><div class="lbl">Shift end</div><div class="val">{fmt_dt(r["Shift End"])}</div></div></div>'
            f'{blocks}<div class="foot">{r["Readings"]} readings &nbsp;•&nbsp; first {fmt_t(r["First Reading"])} '
            f'&nbsp;•&nbsp; last {fmt_t(r["Last Reading"])}</div></div>')
    return '<div class="grid">' + "".join(out) + "</div>"


def cards_by_date(summ):
    """One block of shift cards per date (date-wise view); a single date gives plain cards."""
    dates_ = sorted(summ["Shift Date"].unique())
    if len(dates_) <= 1:
        return cards_html(summ)
    return "".join(f'<div class="sec dt">📅 {x.strftime("%Y-%m-%d (%A)")}</div>'
                   + cards_html(summ[summ["Shift Date"] == x], compact=True) for x in dates_)


# ----------------------------------------------------------------------------
# 4. CHARTS
# ----------------------------------------------------------------------------
def _style(fig, th, title, height=400):
    fig.update_layout(
        title=dict(text=title, x=0.01, font=dict(size=16)), height=height, dragmode="zoom", hovermode="closest",
        paper_bgcolor=th["card"], plot_bgcolor=th["card"], font=dict(color=th["text"], family="Segoe UI, Arial"),
        margin=dict(l=55, r=20, t=75, b=45), legend=dict(orientation="h", y=1.14, x=0.0),
        modebar=dict(bgcolor="rgba(0,0,0,0)", color=th["muted"], activecolor=th["accent"]))
    fig.update_xaxes(gridcolor=th["grid"], zeroline=False)
    fig.update_yaxes(gridcolor=th["grid"], zeroline=False)
    return fig


def fig_trend(df, summ, col, lab, unit, theme, mk=None):
    th = THEMES[theme]
    mk = summ if mk is None else mk
    seen = set()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df["Time"], y=df[col], mode="lines", line=dict(color=th["muted"], width=1),
                             opacity=0.6, showlegend=False, hoverinfo="skip"))
    for _, r in summ.iterrows():
        s = r["Shift"]
        fig.add_shape(type="rect", xref="x", yref="paper", x0=r["Shift Start"], x1=r["Shift End"], y0=0, y1=1,
                      fillcolor=COLORS[s], opacity=th["shade"], line_width=0, layer="below")
        fig.add_annotation(x=r["Shift Start"] + dt.timedelta(hours=4), y=1, yref="paper", text=f"<b>Shift {s}</b>",
                           showarrow=False, yanchor="bottom", font=dict(color=COLORS[s], size=12))
        if s in seen:
            continue
        seen.add(s)
        d = df[df["Shift"] == s]
        fig.add_trace(go.Scatter(x=d["Time"], y=d[col], mode="markers", name=f"Shift {s}",
                                 marker=dict(color=COLORS[s], size=5),
                                 hovertemplate=f"%{{y}} {unit}<br>%{{x|%Y-%m-%d %H:%M:%S}}<extra>Shift {s}</extra>"))
    for kind, sym, colr in (("Max", "triangle-up", th["max"]), ("Min", "triangle-down", th["min"])):
        fig.add_trace(go.Scatter(
            x=mk[f"{lab} {kind} At"], y=mk[f"{lab} {kind}"], mode="markers+text", name=kind,
            text=[f"{kind} {v:g}" if len(mk) <= 6 else "" for v in mk[f"{lab} {kind}"]],
            textposition="top center" if kind == "Max" else "bottom center",
            marker=dict(symbol=sym, size=13, color=colr, line=dict(color="#FFFFFF", width=1)),
            hovertemplate=f"{kind}: %{{y}} {unit}<br>%{{x|%Y-%m-%d %H:%M:%S}}<extra></extra>"))
    _style(fig, th, f"{col} trend ({unit})")
    fig.update_xaxes(range=[summ["Shift Start"].min(), summ["Shift End"].max()], tickformat="%H:%M:%S<br>%Y-%m-%d")
    fig.update_yaxes(title=unit)
    return fig


def fig_bars(summ, col, lab, unit, theme):
    th = THEMES[theme]
    multi = summ["Shift Start"].dt.date.nunique() > 1
    x = [f"{s}<br>{a:%m-%d}" if multi else f"Shift {s}" for s, a in zip(summ["Shift"], summ["Shift Start"])]
    fig = go.Figure()
    fig.add_bar(x=x, y=summ[f"{lab} Max"], name="Max", marker_color=th["bar_max"], text=summ[f"{lab} Max"],
                textposition="outside", hovertemplate=f"Max: %{{y}} {unit}<extra></extra>")
    fig.add_bar(x=x, y=summ[f"{lab} Min"], name="Min", marker_color=th["bar_min"], text=summ[f"{lab} Min"],
                textposition="outside", hovertemplate=f"Min: %{{y}} {unit}<extra></extra>")
    _style(fig, th, f"Max vs Min ({unit})")
    fig.update_layout(barmode="group", hovermode="x")
    fig.update_yaxes(title=unit, rangemode="tozero")
    return fig


def mpl_images(df, summ):
    """PNG charts (always light) for PDF / PowerPoint."""
    out = {}
    fig, axes = plt.subplots(2, 1, figsize=(11, 6), sharex=True)
    for ax, (col, lab, unit, _) in zip(axes, METRICS):
        ax.plot(df["Time"], df[col], color="#BBBBBB", lw=0.8)
        labelled = set()
        for _, r in summ.iterrows():
            s = r["Shift"]
            ax.axvspan(r["Shift Start"], r["Shift End"], color=COLORS[s], alpha=0.08)
            d = df[df["Shift"] == s]
            ax.scatter(d["Time"], d[col], s=7, color=COLORS[s], label=None if s in labelled else f"Shift {s}")
            labelled.add(s)
            if len(summ) <= 6: ax.annotate(f"max {r[f'{lab} Max']:g}", (r[f"{lab} Max At"], r[f"{lab} Max"]), fontsize=8,
                        color="#DC2626", xytext=(0, 6), textcoords="offset points", ha="center")
            if len(summ) <= 6: ax.annotate(f"min {r[f'{lab} Min']:g}", (r[f"{lab} Min At"], r[f"{lab} Min"]), fontsize=8,
                        color="#2563EB", xytext=(0, -12), textcoords="offset points", ha="center")
        ax.set_ylabel(f"{col} ({unit})")
        ax.grid(alpha=.3)
    axes[0].legend(ncol=3, loc="upper right")
    axes[1].set_xlim(summ["Shift Start"].min(), summ["Shift End"].max())
    fig.autofmt_xdate(); fig.tight_layout()
    b = io.BytesIO(); fig.savefig(b, format="png", dpi=150); plt.close(fig)
    out["trend"] = b.getvalue()

    fig, axes = plt.subplots(1, 2, figsize=(11, 4))
    x = np.arange(len(summ))
    multi = summ["Shift Start"].dt.date.nunique() > 1
    xl = [f"{s}\n{a:%m-%d}" if multi else f"Shift {s}" for s, a in zip(summ["Shift"], summ["Shift Start"])]
    for ax, (col, lab, unit, _) in zip(axes, METRICS):
        ax.bar(x - .2, summ[f"{lab} Max"], .4, color="#F97316", label="Max")
        ax.bar(x + .2, summ[f"{lab} Min"], .4, color="#14B8A6", label="Min")
        for i, (mx, mn) in enumerate(zip(summ[f"{lab} Max"], summ[f"{lab} Min"])):
            ax.text(i - .2, mx, f"{mx:g}", ha="center", va="bottom", fontsize=8)
            ax.text(i + .2, mn, f"{mn:g}", ha="center", va="bottom", fontsize=8)
        ax.set_xticks(x); ax.set_xticklabels(xl)
        ax.set_title(f"{col} ({unit})"); ax.legend(); ax.grid(axis="y", alpha=.3)
    fig.tight_layout()
    b = io.BytesIO(); fig.savefig(b, format="png", dpi=150); plt.close(fig)
    out["bars"] = b.getvalue()
    return out


# ----------------------------------------------------------------------------
# 5. EXPORTS
# ----------------------------------------------------------------------------
def export_excel(df, summ, d) -> bytes:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    out = pd.DataFrame({"Shift Date": summ["Shift Date"].map(lambda x: x.strftime("%Y-%m-%d")), "Shift": summ["Shift"], "Shift Start": summ["Shift Start"].map(fmt_dt),
                        "Shift End": summ["Shift End"].map(fmt_dt), "Status": summ["Status"],
                        "Readings": summ["Readings"], "First Reading": summ["First Reading"].map(fmt_dt),
                        "Last Reading": summ["Last Reading"].map(fmt_dt)})
    for col, lab, unit, _ in METRICS:
        out[f"{col} MAX ({unit})"] = summ[f"{lab} Max"]
        out[f"{col} MAX time(s)"] = summ[f"{lab} Max All"]
        out[f"{col} MIN ({unit})"] = summ[f"{lab} Min"]
        out[f"{col} MIN time(s)"] = summ[f"{lab} Min All"]
    data = df[["Time", "Shift", "Temperature", "Humidity"]].rename(
        columns={"Temperature": "Temperature °C", "Humidity": "Humidity %RH"})
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as xw:
        out.to_excel(xw, sheet_name="Shift Summary", index=False)
        data.to_excel(xw, sheet_name="Data", index=False)
        thin = Side(style="thin", color="BBBBBB")
        for ws in xw.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1E293B")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    c.alignment = Alignment(horizontal="center")
                    c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            for colx in ws.columns:
                ws.column_dimensions[colx[0].column_letter].width = min(
                    60, max(len(str(c.value or "")) for c in colx) + 3)
            ws.freeze_panes = "A2"
        for row in xw.book["Data"].iter_rows(min_row=2, max_col=1):
            row[0].number_format = "yyyy-mm-dd hh:mm:ss"
    return b.getvalue()


def export_html(df, summ, d, theme, name) -> str:
    th = THEMES[theme]
    parts = [header_html(d, name, len(df)), cards_by_date(summ)]
    first = True
    for col, lab, unit, ic in METRICS:
        parts.append(f'<div class="sec">{ic} {col} ({unit})</div>' + html_table(*rows_for(summ, lab)))
        for fig in (fig_trend(df, summ, col, lab, unit, theme), fig_bars(summ, col, lab, unit, theme)):
            parts.append('<div style="margin-bottom:14px">' + fig.to_html(
                full_html=False, include_plotlyjs=True if first else False, config=PLOT_CFG) + "</div>")
            first = False
    body_css = (f"body{{background:{th['bg']};font-family:'Segoe UI',Arial,sans-serif;color:{th['text']};"
                f"margin:0 auto;padding:24px;max-width:1300px}}")
    return (f"<!DOCTYPE html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,"
            f"initial-scale=1'><title>Shift Report {d}</title><style>{body_css}{css_for(theme, False)}</style></head>"
            f"<body>{''.join(parts)}</body></html>")


def export_pdf(df, summ, d, name) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak

    sty = getSampleStyleSheet()
    imgs = mpl_images(df, summ)
    b = io.BytesIO()
    doc = SimpleDocTemplate(b, pagesize=landscape(A4), leftMargin=12*mm, rightMargin=12*mm,
                            topMargin=12*mm, bottomMargin=12*mm)

    def table(data):
        t = Table(data, repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
                               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                               ("GRID", (0, 0), (-1, -1), .4, colors.grey), ("FONTSIZE", (0, 0), (-1, -1), 8),
                               ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")])]))
        return t

    story = [Paragraph("Shift-wise Temperature &amp; Humidity Report", sty["Title"]),
             Paragraph(f"Shift date: <b>{d.strftime('%A, %Y-%m-%d')}</b> &nbsp; | &nbsp; File: {name}", sty["Normal"]),
             Spacer(1, 10)]
    for col, lab, unit, _ in METRICS:
        head, rows = rows_for(summ, lab)
        head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
        story += [Paragraph(f"{col} ({unit})", sty["Heading2"]), table([head] + rows), Spacer(1, 10)]
    story += [PageBreak(), Image(io.BytesIO(imgs["bars"]), width=230*mm, height=230*mm*4/11), PageBreak(),
              Image(io.BytesIO(imgs["trend"]), width=250*mm, height=250*mm*6/11)]
    doc.build(story)
    return b.getvalue()


def export_pptx(df, summ, d, name) -> bytes:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
    title_only = prs.slide_layouts[5]
    imgs = mpl_images(df, summ)
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Shift-wise Temperature & Humidity Report"
    s.placeholders[1].text = f"Shift date: {d.strftime('%A, %Y-%m-%d')}\nFile: {name}"
    for col, lab, unit, _ in METRICS:
        s = prs.slides.add_slide(title_only)
        s.shapes.title.text = f"{col} ({unit}) - Max / Min by shift"
        head, rows = rows_for(summ, lab)
        head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
        data = [head] + rows
        tbl = s.shapes.add_table(len(data), len(head), Inches(.4), Inches(1.8), Inches(12.5),
                                 Inches(min(.7, 5.2 / len(data))) * len(data)).table
        for i, row in enumerate(data):
            for j, v in enumerate(row):
                tbl.cell(i, j).text = str(v)
                tbl.cell(i, j).text_frame.paragraphs[0].font.size = Pt(12 if len(data) <= 8 else 8)
    for key, ttl in (("bars", "Max vs Min by shift"), ("trend", "Trend over the shift day")):
        s = prs.slides.add_slide(title_only)
        s.shapes.title.text = ttl
        if key == "bars":
            pic = s.shapes.add_picture(io.BytesIO(imgs[key]), Inches(.4), Inches(1.7), width=Inches(12.5))
        else:
            pic = s.shapes.add_picture(io.BytesIO(imgs[key]), Inches(.4), Inches(1.5), height=Inches(5.7))
            pic.left = int((prs.slide_width - pic.width) / 2)
    b = io.BytesIO(); prs.save(b)
    return b.getvalue()


@st.cache_data(show_spinner="Preparing reports...")
def build_exports(df, summ, d, theme, name):
    return {"xlsx": export_excel(df, summ, d), "pdf": export_pdf(df, summ, d, name),
            "html": export_html(df, summ, d, theme, name), "pptx": export_pptx(df, summ, d, name)}


# ----------------------------------------------------------------------------
# 5. STORAGE  (one website: History and Watchlist are stored separately)
# ----------------------------------------------------------------------------
DATA_DIR = os.environ.get("DATA_DIR") or os.path.join(os.path.dirname(os.path.abspath(__file__)), "published")


def cfg(key, default=""):
    """Setting from environment variable, else Streamlit secrets."""
    v = os.environ.get(key)
    if v:
        return v
    try:
        return str(st.secrets.get(key, default))
    except Exception:
        return default


@dataclass(frozen=True)
class DateSpan:
    """Stands in for a single date when the report covers all dates."""
    a: dt.date
    b: dt.date
    label: str = "All dates"

    def strftime(self, fmt):
        return "alldates" if fmt == "%Y%m%d" else f"{self.label} ({self.a:%Y-%m-%d} to {self.b:%Y-%m-%d})"

    def __str__(self):
        return f"{self.a} to {self.b}"


def _gh():
    tok, repo = cfg("GITHUB_TOKEN"), cfg("GITHUB_REPO")
    if not (tok and repo):
        return None
    return repo, {"Authorization": f"Bearer {tok}", "X-GitHub-Api-Version": "2022-11-28"}


def _store_put(name, data: bytes):
    gh = _gh()
    if gh is None:                                   # local shared folder
        path = os.path.join(DATA_DIR, name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path + ".tmp", "wb") as fh:
            fh.write(data)
        os.replace(path + ".tmp", path)
        return
    import requests                                  # private GitHub data repo (for cloud)
    repo, h = gh
    url = f"https://api.github.com/repos/{repo}/contents/{name}"
    r = requests.get(url, headers=h, timeout=30)
    body = {"message": f"publish {name}", "content": base64.b64encode(data).decode()}
    if r.ok:
        body["sha"] = r.json()["sha"]
    requests.put(url, headers=h, json=body, timeout=120).raise_for_status()


def _store_get(name):
    gh = _gh()
    if gh is None:
        path = os.path.join(DATA_DIR, name)
        if not os.path.exists(path):
            return None
        with open(path, "rb") as fh:
            return fh.read()
    import requests
    repo, h = gh
    r = requests.get(f"https://api.github.com/repos/{repo}/contents/{name}",
                     headers={**h, "Accept": "application/vnd.github.raw+json"}, timeout=30)
    return r.content if r.ok else None


def _store_del(name):
    gh = _gh()
    if gh is None:
        path = os.path.join(DATA_DIR, name)
        if os.path.exists(path):
            os.remove(path)
        return
    import requests
    repo, h = gh
    url = f"https://api.github.com/repos/{repo}/contents/{name}"
    r = requests.get(url, headers=h, timeout=30)
    if r.ok:
        requests.delete(url, headers=h, json={"message": f"delete {name}", "sha": r.json()["sha"]},
                        timeout=60).raise_for_status()


# One manifest holds: the upload HISTORY, the WATCHLIST and the hash-linked chain (audit log of both).
MAX_HISTORY = max(50, int(cfg("MAX_HISTORY", "200") or 200))
GENESIS = "0" * 64
WHERE = {"history": "entries", "watchlist": "watch"}          # place -> key inside the manifest
WHERE_NAME = {"history": "History", "watchlist": "Watchlist"}


def _manifest():
    b = _store_get("manifest.json")
    m = json.loads(b) if b else {}
    m.setdefault("version", 0)
    m.setdefault("entries", [])                                 # History items
    m.setdefault("chain", [])
    if "watch" not in m:                                        # older file: those dashboards were on the watchlist too
        m["watch"] = [dict(e) for e in m["entries"]]
    m.pop("lists", None)                                        # lists were removed
    return m


@st.cache_data(ttl=5, show_spinner=False)
def read_manifest():
    return _manifest()


def _save(m, bump=True):
    if bump:                                                      # access logs do not refresh every device
        m["version"] = m.get("version", 0) + 1
    _store_put("manifest.json", json.dumps(m, indent=1).encode())     # written last: viewers never see half-done work
    read_manifest.clear()


def _now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _sha(obj):
    return hashlib.sha256(json.dumps(obj, sort_keys=True).encode()).hexdigest()


def _data_id(e):
    """Id of the stored CSV of a single-file item (older items used their own id)."""
    return e.get("data", e["id"])


def _files(e):
    """Dashboards inside one History / Watchlist item. A Watchlist item can hold SEVERAL files."""
    if e.get("files"):
        return e["files"]
    return [{"data": _data_id(e), "file_name": e["file_name"], "rows": e.get("rows", 0),
             "from": e.get("from"), "to": e.get("to")}]


def _data_ids(e):
    return [f["data"] for f in _files(e)]


@st.cache_resource
def _lock():
    return threading.RLock()


def _locked(fn):
    """Only one change to the manifest / chain at a time (keeps the block numbers correct)."""
    def inner(*a, **k):
        with _lock():
            return fn(*a, **k)
    inner.__name__ = fn.__name__
    return inner


# ---- who opened the website (used ONLY for the Watchlist chain) ----
def client_info():
    """Device / OS / browser / IP of the person using this session (best effort)."""
    info = {"device": "Computer", "os": "Unknown", "browser": "Unknown", "ip": "unknown", "host": ""}
    try:
        hd = st.context.headers
        txt = lambda v: v if isinstance(v, str) else ""            # only real text goes into the chain
        ua = txt(hd.get("User-Agent"))
        info["host"] = txt(hd.get("Host"))
        xff = txt(hd.get("X-Forwarded-For")) or txt(hd.get("X-Real-Ip"))
        ip = xff.split(",")[0].strip() if xff else txt(getattr(st.context, "ip_address", None))
        info["ip"] = ip or "local / unknown"
    except Exception:
        ua = ""
    if re.search(r"iPad|Tablet", ua):
        info["device"] = "Tablet"
    elif re.search(r"Mobi|iPhone|Android", ua):
        info["device"] = "Mobile"
    for pat, name in ((r"Windows NT 1[01]", "Windows 10/11"), (r"Windows", "Windows"), (r"Android", "Android"),
                      (r"iPhone|iPad|iPod", "iOS"), (r"Mac OS X|Macintosh", "macOS"), (r"CrOS", "ChromeOS"),
                      (r"Linux", "Linux")):
        if re.search(pat, ua):
            info["os"] = name
            break
    for pat, name in ((r"Edg/", "Edge"), (r"OPR/|Opera", "Opera"), (r"Firefox/", "Firefox"),
                      (r"Chrome/|CriOS", "Chrome"), (r"Safari/", "Safari")):
        if re.search(pat, ua):
            info["browser"] = name
            break
    return info


def _mask_ip(ip):
    if re.fullmatch(r"\d+\.\d+\.\d+\.\d+", ip or ""):
        return ".".join(ip.split(".")[:2]) + ".x.x"
    return (ip[:6] + "…") if ip and ip[0].isalnum() else ip


def who_line(w, admin):
    """One readable line. Visitors only see a hidden IP; the admin sees everything."""
    if not w:
        return ""
    ip = w.get("ip", "")
    ip = ip if admin else _mask_ip(ip)
    host = f' • site: {esc(w["host"])}' if (admin and w.get("host")) else ""
    return (f'💻 {esc(w.get("device", ""))} • {esc(w.get("os", ""))} • {esc(w.get("browser", ""))} '
            f'• IP {esc(ip)}{host} • {esc(w.get("role", "viewer"))}')


def _block(m, typ, **info):
    """Append one block; each block stores the hash of the block before it (tamper-evident chain)."""
    b = {"index": len(m["chain"]) + 1, "type": typ, "time": _now(), **info,
         "prev": m["chain"][-1]["hash"] if m["chain"] else GENESIS}
    b["hash"] = _sha(b)
    m["chain"].append(b)
    return b


def verify_chain(chain):
    """None if the chain is intact, else the index of the first broken block."""
    prev = GENESIS
    for b in chain:
        if b["prev"] != prev or _sha({k: v for k, v in b.items() if k != "hash"}) != b["hash"]:
            return b["index"]
        prev = b["hash"]
    return None


def _drop_unused_data(m, data_ids):
    """Delete a stored CSV only when neither History nor Watchlist still uses it."""
    used = {d for key in WHERE.values() for e in m[key] for d in _data_ids(e)}
    for did in set(data_ids) - used:
        _store_del(f"data/{did}.csv")
    read_entry.clear()


@_locked
def publish_many(items, to_history=False, to_watchlist=False, group_name=None, who=None):
    """items = [(dashboard_name, dataframe, source_file_name)].
    History and Watchlist: each gets ONE item that holds all the files of this upload (opened with a dropdown)."""
    if not (to_history or to_watchlist):
        raise ValueError("Tick at least one box: History or Watchlist.")
    m = _manifest()
    now = _now()
    files = []
    for name, raw, source in items:
        did = uuid.uuid4().hex[:10]
        csv = raw[["Time", "Temperature", "Humidity"]].to_csv(index=False).encode()
        _store_put(f"data/{did}.csv", csv)
        files.append({"data": did, "file_name": name, "source": source, "rows": int(len(raw)),
                      "from": str(raw["Time"].min()), "to": str(raw["Time"].max()),
                      "hash": hashlib.sha256(csv).hexdigest()})
    gname = (group_name or "").strip() or (files[0]["file_name"] if len(files) == 1
                                           else f'{files[0]["file_name"]} + {len(files) - 1} more')
    for where, wanted in (("history", to_history), ("watchlist", to_watchlist)):
        if not wanted:
            continue
        rec = {"id": uuid.uuid4().hex[:10], "file_name": gname, "published_at": now, "files": files,
               "rows": sum(f["rows"] for f in files)}
        extra = {"by": who or {}} if where == "watchlist" else {}      # only the Watchlist records the system used
        blk = _block(m, "upload", where=where, entry_id=rec["id"], file_name=gname, rows=rec["rows"],
                     files=[f["file_name"] for f in files], data_hash=_sha([f["hash"] for f in files]), **extra)
        rec["block"], rec["block_hash"] = blk["index"], blk["hash"]
        m[WHERE[where]].append(rec)
    dropped = []
    while len(m["entries"]) > MAX_HISTORY:                      # keep the newest MAX_HISTORY (never less than 50)
        old = m["entries"].pop(0)
        _block(m, "delete", where="history", entry_id=old["id"], file_name=old["file_name"], reason="history limit")
        dropped += _data_ids(old)
    _save(m)
    _drop_unused_data(m, dropped)
    return len(items)


@_locked
def log_access(action, entry=None, file_name=None, once_key=None):
    """Add an 'access' block to the Watchlist chain: WHO (which system) opened the Watchlist / a dashboard.
    Done once per browser session for the same action. Never stops the page if it fails."""
    done = st.session_state.setdefault("logged", set())
    k = once_key or (action, (entry or {}).get("id"), file_name)
    if k in done:
        return False
    done.add(k)
    try:
        who = {**client_info(), "role": "admin" if is_admin() else "viewer"}
        m = _manifest()
        _block(m, "access", where="watchlist", action=action,
               entry_id=(entry or {}).get("id", ""), file_name=file_name or (entry or {}).get("file_name", ""),
               by=who)
        _save(m, bump=False)
        return True
    except Exception:
        return False


@_locked
def delete_record(where, rid):
    """Delete ONE item from History or from Watchlist. The other place is not touched."""
    m = _manifest()
    key = WHERE[where]
    e = next((x for x in m[key] if x["id"] == rid), None)
    if e is None:
        return
    m[key] = [x for x in m[key] if x["id"] != rid]
    _block(m, "delete", where=where, entry_id=rid, file_name=e["file_name"],
           reason=f"deleted from {WHERE_NAME[where]}")
    _save(m)
    _drop_unused_data(m, _data_ids(e))


@_locked
def clear_records(where):
    """Clear ALL items of History or of Watchlist. The other place is not touched."""
    m = _manifest()
    key = WHERE[where]
    old = m[key]
    m[key] = []
    _block(m, "clear", where=where, count=len(old), reason=f"{WHERE_NAME[where]} cleared")
    _save(m)
    _drop_unused_data(m, [d for e in old for d in _data_ids(e)])


@st.cache_data(show_spinner="Loading dashboard...")
def read_entry(eid):
    b = _store_get(f"data/{eid}.csv")
    return None if b is None else pd.read_csv(io.BytesIO(b), parse_dates=["Time"])


@st.fragment(run_every=15)
def watch(version):
    """Every 15 s check whether something was uploaded / deleted (on any device), then reload."""
    if read_manifest().get("version") != version:
        st.rerun()


def is_admin() -> bool:
    """True when no ADMIN_PASSWORD is set, or when the password was entered in this browser session."""
    return not cfg("ADMIN_PASSWORD") or bool(st.session_state.get("admin_ok"))


def admin_login_box():
    st.sidebar.markdown("### 🔒 Admin login")
    p = st.sidebar.text_input("Admin password", type="password", key="admin_pw")
    if p and p == cfg("ADMIN_PASSWORD"):
        st.session_state["admin_ok"] = True
        st.rerun()
    elif p:
        st.sidebar.error("Wrong password.")
    st.sidebar.caption("Visitors can view the Watchlist. Log in to upload, delete or clear.")


@st.cache_data(show_spinner="Reading file...")
def load_bytes(name, data):
    return load_data(io.BytesIO(data), name)


# ----------------------------------------------------------------------------
# 6. STREAMLIT UI
# ----------------------------------------------------------------------------
def render(raw, name, theme):
    df = add_shift(raw)
    interval = raw["Time"].diff().median()
    interval = interval if pd.notna(interval) else pd.Timedelta(minutes=10)

    counts = df.groupby("Shift Date").size()
    shifts_on = df.groupby("Shift Date")["Shift"].agg(lambda x: "/".join(sorted(set(x))))
    dates = sorted(counts.index)
    t0, t1 = raw["Time"].min(), raw["Time"].max()
    mins = int(round(interval.total_seconds() / 60))
    st.sidebar.markdown("### 📂 Data in your file")
    st.sidebar.markdown(
        f'<div class="rng"><b>From:</b> {fmt_dt(t0)}<br><b>To:</b> {fmt_dt(t1)}<br>'
        f'<b>{len(dates)}</b> shift date(s) &nbsp;•&nbsp; <b>{len(raw)}</b> readings &nbsp;•&nbsp; every {mins} min</div>',
        unsafe_allow_html=True)
    st.sidebar.markdown("### 📅 Date selection")
    view = st.sidebar.radio("Choose", ["All dates", "Date range", "Particular date"], key="viewmode",
                            help="All dates: every date one after another, shift-wise. "
                                 "Date range: only the dates between From and To, shift-wise. "
                                 "Particular date: only the date you pick, shift-wise.")
    all_mode = view in ("All dates", "Date range")
    range_mode = view == "Date range"
    d = None
    r0, r1 = dates[0], dates[-1]
    if range_mode:
        fmt_d = lambda x: x.strftime("%Y-%m-%d (%a)")
        r0 = st.sidebar.selectbox("From date", dates, index=0, format_func=fmt_d, key=f"rf_{name}")
        r1 = st.sidebar.selectbox("To date", dates, index=len(dates) - 1, format_func=fmt_d, key=f"rt_{name}")
        if r0 > r1:
            st.sidebar.error("'From date' must be before or equal to 'To date'.")
            st.warning("Please choose a valid date range in the sidebar.")
            return
        st.sidebar.caption(f"Showing {r0} to {r1}: temperature and humidity of each date, shift-wise.")
    elif all_mode:
        st.sidebar.caption(f"Showing all {len(dates)} dates in your file ({dates[0]} to {dates[-1]}): "
                           "temperature and humidity of each date, shift-wise.")
    else:
        labels = {x: f"{x.strftime('%Y-%m-%d (%a)')}  •  {counts[x]} readings" for x in dates}
        d = st.sidebar.selectbox("Only dates found in your file", dates, index=dates.index(counts.idxmax()),
                                 format_func=labels.get, key=f"date_{name}")
        st.sidebar.caption(f"Shifts with data on this date: {shifts_on[d].replace('/', ', ')}. "
                           "Shift C starts at 23:00 on the selected date and ends 07:00 next day.")
    st.sidebar.markdown("### 🔀 Shifts")
    picked = [s for s in "ABC" if st.sidebar.checkbox(
        f"Shift A  (07:00 - 15:00)" if s == "A" else
        f"Shift B  (15:00 - 23:00)" if s == "B" else "Shift C  (23:00 - 07:00)", True, key=f"sh_{s}")]

    if all_mode:
        day = df[df["Shift"].isin(picked) & (df["Shift Date"] >= r0) & (df["Shift Date"] <= r1)].reset_index(drop=True)
    else:
        day = df[(df["Shift Date"] == d) & (df["Shift"].isin(picked))].reset_index(drop=True)
    filtered = False
    if len(day) > 1 and not all_mode:
        st.sidebar.markdown("### ⏱️ Time range")
        stamps = list(day["Time"].dt.to_pydatetime())
        lo, hi = st.sidebar.select_slider(
            "Times found in your file", options=stamps, value=(stamps[0], stamps[-1]),
            format_func=lambda x: x.strftime("%Y-%m-%d %H:%M:%S"), key=f"time_{name}_{d}_{''.join(picked)}")
        st.sidebar.caption("Drag the handles to analyse only part of the day. "
                           "Default = the full shift day.")
        filtered = (lo, hi) != (stamps[0], stamps[-1])
        day = day[(day["Time"] >= lo) & (day["Time"] <= hi)].reset_index(drop=True)
    if day.empty:
        st.warning("No readings found for this selection. Pick another date or shift.")
        return
    if all_mode:
        daily = pd.concat([summarize_day(g, x, interval) for x, g in day.groupby("Shift Date")], ignore_index=True)
        summ = daily
        d = DateSpan(day["Shift Date"].min(), day["Shift Date"].max(), "Date range" if range_mode else "All dates")
    else:
        summ = summarize_day(day, d, interval)
        daily = summ
    if filtered:
        summ["Status"] = "Time-filtered"

    st.markdown(header_html(d, name, len(day), f"<br>Data in file: {fmt_dt(t0)} &nbsp;→&nbsp; {fmt_dt(t1)}"
                + (f"<br>Selected time window: {fmt_dt(day['Time'].min())} &nbsp;→&nbsp; {fmt_dt(day['Time'].max())}"
                   if filtered else "")),
                unsafe_allow_html=True)
    st.markdown(cards_by_date(summ) if all_mode else cards_html(summ), unsafe_allow_html=True)

    t1, t2, t3 = st.tabs(["📊 Charts", "📋 Summary tables", "🗂️ Raw data"])
    with t1:
        st.caption("Chart tools (top-right of each chart): zoom, pan, zoom in/out, autoscale, reset axes. "
                   "Double-click a chart to reset it. Mouse wheel also zooms.")
        for col, lab, unit, ic in METRICS:
            st.markdown(f'<div class="sec">{ic} {col} ({unit})</div>', unsafe_allow_html=True)
            a, b = st.columns([2, 1])
            a.plotly_chart(fig_trend(day, daily, col, lab, unit, theme, mk=summ), theme=None, config=PLOT_CFG, key=f"tr_{lab}")
            b.plotly_chart(fig_bars(summ, col, lab, unit, theme), theme=None, config=PLOT_CFG, key=f"br_{lab}")
    with t2:
        for col, lab, unit, ic in METRICS:
            head, rows = rows_for(summ, lab)
            head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
            st.markdown(f'<div class="sec">{ic} {col}' + (" - date-wise" if all_mode else "") + '</div>'
                        + html_table(head, rows), unsafe_allow_html=True)
    with t3:
        rows = [[fmt_dt(r.Time), f"Shift {r.Shift}", f"{r.Temperature:g}", f"{r.Humidity:g}"]
                for r in day.head(3000).itertuples()]
        if len(day) > 3000:
            st.caption("Showing the first 3000 readings. Downloads contain everything.")
        st.markdown(html_table(["Time", "Shift", "Temperature (°C)", "Humidity (%RH)"], rows), unsafe_allow_html=True)

    st.markdown('<div class="sec">⬇️ Download report</div>', unsafe_allow_html=True)
    st.caption(f"Reports are created for the selected shift date: {d.strftime('%Y-%m-%d')}")
    ex = build_exports(day, daily, d, theme, name)
    tag = d.strftime("%Y%m%d")
    c1, c2, c3, c4 = st.columns(4)
    c1.download_button("📗  Download Excel", ex["xlsx"], f"shift_report_{tag}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_x")
    c2.download_button("📕  Download PDF", ex["pdf"], f"shift_report_{tag}.pdf", "application/pdf", key="dl_p")
    c3.download_button("🌐  Download Web page", ex["html"], f"shift_report_{tag}.html", "text/html", key="dl_h")
    c4.download_button("📙  Download PowerPoint", ex["pptx"], f"shift_report_{tag}.pptx",
                       "application/vnd.openxmlformats-officedocument.presentationml.presentation", key="dl_o")
    for c, t in zip((c1, c2, c3, c4), ("Summary + data sheets", "Printable report", "Interactive, opens in browser",
                                       "Slides with tables and charts")):
        c.markdown(f'<div class="dlsub">{t}</div>', unsafe_allow_html=True)


def _open(item, where="history"):
    """Open a History / Watchlist item in the Dashboard menu (several files -> dropdown to choose)."""
    st.session_state["open_item"] = {"id": item["id"], "name": item["file_name"], "where": where,
                                     "files": _files(item), "entry": {"id": item["id"], "file_name": item["file_name"]}}
    st.session_state["nav"] = "📊 Dashboard"


def _flash(kind, msg):
    st.session_state["flash"] = (kind, msg)


def _clear_cb(where):
    key = f"clear_ok_{where}"
    if st.session_state.get(key):
        clear_records(where)
        st.session_state[key] = False
        _flash("ok", f"All {WHERE_NAME[where]} cleared. The other menu was not changed.")


def _title(txt, sub=""):
    st.markdown(f'<div class="hdr"><div class="ht">{txt}</div><div class="hs">{sub}</div></div>', unsafe_allow_html=True)


def _clear_box(where, count):
    """'Enable' tick-box + clear button. Works only on History or only on Watchlist."""
    name = WHERE_NAME[where].lower()
    with st.expander(f"🧹 Clear all {name}"):
        st.checkbox(f"Enable: yes, delete ALL {name} items", key=f"clear_ok_{where}")
        st.button(f"🧹 Clear all {name}", key=f"clear_btn_{where}", on_click=_clear_cb, args=(where,),
                  disabled=not (st.session_state.get(f"clear_ok_{where}") and count))
        st.caption(f"Only the {name} is cleared. Nothing else is changed.")


def _block_line(b):
    if b["type"] == "upload":
        extra = f' &nbsp;•&nbsp; {len(b["files"])} dashboards: ' + esc(", ".join(b["files"])) if len(b.get("files", [])) > 1 else ""
        return f'📄 {esc(b["file_name"])} &nbsp;•&nbsp; {b["rows"]} readings{extra}'
    if b["type"] == "access":
        return f'🌐 {esc(b.get("action", "opened"))}' + (f': {esc(b["file_name"])}' if b.get("file_name") else "")
    if b["type"] == "delete":
        return f'🗑️ removed {esc(b["file_name"])} ({esc(b.get("reason", ""))})'
    return f'🧹 {b.get("count", 0)} dashboard(s) cleared'


def view_watchlist(m, admin):
    if log_access("opened the Watchlist page", once_key=("page",)):
        m = read_manifest()                                     # show the block that was just added
    items = list(reversed(m["watch"]))
    bad = verify_chain(m["chain"])
    by_index = {b["index"]: b for b in m["chain"]}
    acc = [b for b in m["chain"] if b["type"] == "access"]
    _title("👁️ Watchlist", "Dashboards uploaded to the Watchlist show here for everyone, on every device. "
                           "Files uploaded together stay in ONE item - open it and pick the dashboard you want. "
                           "Every upload and every opening is a block linked to the block before it, "
                           "so any change to the past is detected.")
    if bad is None:
        st.markdown(f'<span class="chain ok">✅ Chain valid • {len(m["chain"])} block(s)</span>', unsafe_allow_html=True)
    else:
        st.markdown(f'<span class="chain warn">❌ Chain broken at block #{bad}</span>', unsafe_allow_html=True)
    st.caption("🌐 Uploading to or opening the Watchlist is recorded with the system used "
               "(device, browser, IP). Visitors see a hidden IP; the admin sees all details.")
    if admin:
        _clear_box("watchlist", len(items))
    if not items:
        st.info("The Watchlist is empty. Dashboards appear here when they are uploaded with 'Watchlist' ticked.")
    for e in items[:100]:
        files = _files(e)
        up = by_index.get(e.get("block"), {}).get("by")
        opened = [b for b in acc if b.get("entry_id") == e["id"]]
        names = ""
        if len(files) > 1:
            names = "<br>".join(f"&nbsp;&nbsp;▫️ {esc(f['file_name'])} • {f['rows']} readings" for f in files)
            names = f'<div class="bs">Contains {len(files)} dashboards:<br>{names}</div>'
        up_line = f'<div class="bs">⬆️ Uploaded from {who_line(up, admin)}</div>' if up else ""
        op_line = (f'<div class="bs">🌐 Opened {len(opened)} time(s) • last: {opened[-1]["time"]}</div>'
                   if opened else "")
        hash_line = (f'<div class="hash">block #{e["block"]} • hash {e["block_hash"][:24]}…</div>'
                     if "block_hash" in e else "")
        c = st.columns([7, 1.2, 1.4] if admin else [8, 1.2])
        c[0].markdown(f'<div class="blk" style="--c:#16A34A"><div class="bt">📄 {esc(e["file_name"])} &nbsp;•&nbsp; '
                      f'{len(files)} dashboard(s) &nbsp;•&nbsp; {e["rows"]} readings</div>'
                      f'<div class="bs">Added {e["published_at"]}</div>{names}{up_line}{op_line}{hash_line}</div>',
                      unsafe_allow_html=True)
        c[1].button("Open", key=f"wo_{e['id']}", on_click=_open, args=(e, "watchlist"))
        if admin and c[2].button("🗑 Delete", key=f"wd_{e['id']}"):
            delete_record("watchlist", e["id"])
            _flash("ok", f"Deleted {e['file_name']} from the Watchlist.")
            st.rerun()
    if len(items) > 100:
        st.caption("Showing the newest 100 items.")

    with st.expander("🔗 Watchlist activity log (blocks)"):
        blocks = [b for b in reversed(m["chain"]) if b.get("where", "watchlist") == "watchlist"]
        if not blocks:
            st.caption("No activity yet.")
        for b in blocks[:100]:
            colr = {"upload": "#16A34A", "access": "#2563EB", "delete": "#DC2626", "clear": "#DC2626"}.get(b["type"], "#64748B")
            by = f'<div class="bs">{who_line(b["by"], admin)}</div>' if b.get("by") else ""
            st.markdown(f'<div class="blk" style="--c:{colr}"><div class="bt">Block #{b["index"]} &nbsp;•&nbsp; '
                        f'{b["type"].upper()} &nbsp;•&nbsp; {b["time"]}</div><div class="bs">{_block_line(b)}</div>{by}'
                        f'<div class="hash">hash {b["hash"][:24]}… ← previous {b["prev"][:24]}…</div></div>',
                        unsafe_allow_html=True)


def view_history(m):
    entries = list(reversed(m["entries"]))
    _title("🕘 Upload history", f"{len(entries)} upload(s) saved • space for {MAX_HISTORY} "
                                f"(oldest are removed automatically after that). "
                                f"Files uploaded together stay in ONE item - open it and pick the dashboard you want. "
                                f"Deleting or clearing here never changes the Watchlist.")
    _clear_box("history", len(entries))
    if not entries:
        st.info("History is empty.")
        return
    per = 25
    pages = (len(entries) - 1) // per + 1
    pg = st.number_input("Page", 1, pages, 1, key="hist_page") if pages > 1 else 1
    for e in entries[(pg - 1) * per: pg * per]:
        files = _files(e)
        names = ""
        if len(files) > 1:
            names = "<br>".join(f"&nbsp;&nbsp;▫️ {esc(f['file_name'])} • {f['rows']} readings" for f in files)
            names = f'<div class="bs">Contains {len(files)} dashboards:<br>{names}</div>'
        c = st.columns([7, 1.2, 1.4])
        c[0].markdown(f'<div class="blk" style="--c:#2563EB"><div class="bt">📄 {esc(e["file_name"])} &nbsp;•&nbsp; '
                      f'{len(files)} dashboard(s) &nbsp;•&nbsp; {e["rows"]} readings</div>'
                      f'<div class="bs">🕒 {e["published_at"]}</div>{names}</div>', unsafe_allow_html=True)
        c[1].button("Open", key=f"ho_{e['id']}", on_click=_open, args=(e, "history"))
        if c[2].button("🗑 Delete", key=f"hd_{e['id']}"):
            delete_record("history", e["id"])
            _flash("ok", f"Deleted {e['file_name']} from History.")
            st.rerun()


def _default_name(fname):
    return os.path.splitext(fname)[0]


def upload_panel():
    """Sidebar: pick files -> Upload -> enter dashboard name(s) -> confirm name(s) -> Upload. Returns the parsed files."""
    n = st.session_state.get("up_key", 0)
    st.sidebar.markdown("### 📁 Data files")
    files = st.sidebar.file_uploader("Upload Excel or CSV (you can select several)",
                                     type=["xlsx", "xls", "xlsm", "csv"], accept_multiple_files=True, key=f"up_{n}")
    parsed = []
    for f in files:
        try:
            parsed.append((f.name, load_bytes(f.name, f.getvalue())))
        except Exception as e:
            st.sidebar.error(f"Could not read {f.name}: {e}")
    if not parsed:
        st.session_state["up_step"] = ""
        return parsed

    sig = tuple(nm for nm, _ in parsed)                        # a different selection starts again at step 1
    if st.session_state.get("up_sig") != sig:
        st.session_state.update(up_sig=sig, up_step="", up_names=[_default_name(nm) for nm in sig], up_group="")
    step = st.session_state.get("up_step", "")

    def _cancel():
        st.session_state["up_step"] = ""
        st.rerun()

    st.sidebar.markdown("### 🔗 Selected files")
    st.sidebar.markdown('<div class="rng">' + "<br>".join(f"📄 {esc(name)}" for name, _ in parsed) + "</div>",
                        unsafe_allow_html=True)

    # ---- step 1: press Upload ----
    if step == "":
        if st.sidebar.button("📤 Upload / Publish", key="publish"):
            st.session_state["up_step"] = "name"
            st.rerun()
        return parsed

    # ---- step 2: enter the dashboard name(s) ----
    if step == "name":
        st.sidebar.markdown("### ✏️ Enter dashboard name")
        names = []
        for i, (fname, _) in enumerate(parsed):
            names.append(st.sidebar.text_input(f"Name for {fname}", value=st.session_state["up_names"][i],
                                              key=f"nm_{n}_{i}", max_chars=80))
        group = ""
        if len(parsed) > 1:
            group = st.sidebar.text_input("Group name (holds all these dashboards)",
                                          value=st.session_state.get("up_group", ""), key=f"grp_{n}", max_chars=80,
                                          placeholder=f"{names[0].strip() or 'Dashboard'} + {len(parsed) - 1} more")
        if st.sidebar.button("➡ Next: confirm name", key="next_name"):
            clean = [x.strip() for x in names]
            if any(not x for x in clean):
                st.sidebar.error("Every dashboard needs a name.")
            elif len({x.lower() for x in clean}) != len(clean):
                st.sidebar.error("Dashboard names must be different from each other.")
            else:
                st.session_state.update(up_names=clean, up_group=group.strip(), up_step="confirm")
                st.rerun()
        if st.sidebar.button("✖ Cancel", key="cancel_pub"):
            _cancel()
        return parsed

    # ---- step 3: confirm the name(s), choose where, Upload ----
    names, group = st.session_state["up_names"], st.session_state.get("up_group", "")
    gname = group or (names[0] if len(names) == 1 else f"{names[0]} + {len(names) - 1} more")
    st.sidebar.markdown("### ✅ Confirm dashboard name")
    lines = "<br>".join(f"📊 <b>{esc(nm)}</b> <span style='opacity:.7'>({esc(src)})</span>"
                        for nm, (src, _) in zip(names, parsed))
    extra = f"<br>📦 Group name: <b>{esc(gname)}</b>" if len(names) > 1 else ""
    st.sidebar.markdown(f'<div class="rng">{lines}{extra}</div>', unsafe_allow_html=True)
    to_watch = st.sidebar.checkbox("👁️ Watchlist", value=True, key=f"to_watchlist_{n}")
    to_hist = st.sidebar.checkbox("🕘 Upload history", value=False, key=f"to_history_{n}")
    if to_watch:
        st.sidebar.caption("🌐 The system you upload from (device, browser, IP) is saved in the Watchlist chain.")
    confirm = st.sidebar.button("📤 Upload", key="confirm_pub")
    if st.sidebar.button("✏️ Edit name", key="back_pub"):
        st.session_state["up_step"] = "name"
        st.rerun()
    if st.sidebar.button("✖ Cancel", key="cancel_pub"):
        _cancel()
    if confirm:
        if not (to_hist or to_watch):
            st.sidebar.error("Tick at least one box: Watchlist or Upload history.")
        else:
            try:
                with st.spinner("Uploading..."):
                    who = {**client_info(), "role": "admin" if is_admin() else "viewer"}
                    publish_many([(nm, df, src) for nm, (src, df) in zip(names, parsed)], to_hist, to_watch,
                                 group_name=group, who=who)
                places = " and ".join(x for x, on in (("Watchlist", to_watch), ("History", to_hist)) if on)
                st.session_state.update(up_key=n + 1, up_step="", up_sig=None)
                st.session_state["goto"] = "👁️ Watchlist" if to_watch else "🕘 Upload history"
                _flash("ok", f"{len(parsed)} dashboard(s) uploaded to {places}.")
                st.rerun()
            except Exception as e:
                st.sidebar.error(f"Upload failed: {e}")
    return parsed


def main():
    st.set_page_config(page_title="Shift Dashboard", page_icon="🌡️", layout="wide")
    st.sidebar.markdown("### 🎨 Theme")
    theme = st.sidebar.radio("Theme", ["Light", "Dark"], horizontal=True, label_visibility="collapsed")
    st.markdown(f"<style>{css_for(theme)}</style>", unsafe_allow_html=True)

    m = read_manifest()
    watch(m["version"])                                       # every device refreshes by itself
    admin = is_admin()
    if not admin and st.session_state.get("seen_ver") != m["version"]:   # visitor: show the newest after a change
        for k in ("u_entry", "open_item"):
            st.session_state.pop(k, None)
    st.session_state["seen_ver"] = m["version"]

    goto = st.session_state.pop("goto", None)                 # after Upload -> jump to the menu that was updated
    menu = ["📊 Dashboard", "🕘 Upload history", "👁️ Watchlist"] if admin else ["📊 Dashboard", "👁️ Watchlist"]
    if goto in menu:
        st.session_state["nav"] = goto
    if st.session_state.get("nav") not in menu:
        st.session_state["nav"] = menu[0]
    st.sidebar.markdown("### 🧭 Menu")
    nav = st.sidebar.radio("Menu", menu, key="nav", label_visibility="collapsed")
    if not admin:
        admin_login_box()
    fl = st.session_state.pop("flash", None)
    if fl:
        (st.sidebar.success if fl[0] == "ok" else st.sidebar.error)(fl[1])

    if nav == "🕘 Upload history":
        view_history(m)
        return
    if nav == "👁️ Watchlist":
        view_watchlist(m, admin)
        return

    # ------------------------------ Dashboard menu ------------------------------
    parsed = upload_panel() if admin else []
    opened = st.session_state.get("open_item")
    if opened is not None:                                    # opened from History / Watchlist
        files = opened["files"]
        st.sidebar.markdown(f'<div class="rng">📌 Showing<br><b>{esc(opened["name"])}</b></div>', unsafe_allow_html=True)
        if len(files) > 1:                                    # several dashboards in one item -> dropdown
            st.sidebar.markdown("### 📦 Choose dashboard")
            idx = st.sidebar.selectbox("Dashboard", range(len(files)), key=f"open_pick_{opened['id']}",
                                       format_func=lambda i: f"{files[i]['file_name']}  •  {files[i]['rows']} readings")
        else:
            idx = 0
        cur = files[idx]
        if st.sidebar.button("✖ Close" if admin else "↩ Back to latest dashboards", key="close_open"):
            st.session_state["open_item"] = None
            st.rerun()
        raw = read_entry(cur["data"])
        if raw is not None:
            if opened.get("where") == "watchlist":
                log_access("opened dashboard", opened["entry"], cur["file_name"])
            render(raw, cur["file_name"], theme)
            return
        st.warning("This dashboard is no longer available.")
        return

    if not admin:                                             # visitor: dashboards that are on the Watchlist
        items = list(reversed(m["watch"]))
        if not items:
            _title("🌡️ Shift-wise Temperature &amp; Humidity Dashboard",
                   "No dashboard is on the Watchlist yet. This page updates by itself when one is uploaded.")
            return
        by_id = {e["id"]: e for e in items}
        st.sidebar.markdown("### 📦 Choose Watchlist item")
        pick = st.sidebar.selectbox("Watchlist item", list(by_id), key="u_entry",
                                    format_func=lambda i: f"{by_id[i]['file_name']}  •  {len(_files(by_id[i]))} dashboard(s)  •  {by_id[i]['published_at']}")
        cur_item = by_id[pick]
        files = _files(cur_item)
        if len(files) > 1:
            fi = st.sidebar.selectbox("Dashboard", range(len(files)), key=f"u_file_{pick}",
                                      format_func=lambda i: f"{files[i]['file_name']}  •  {files[i]['rows']} readings")
        else:
            fi = 0
        st.sidebar.caption("Newest first. This page updates by itself when something new is uploaded.")
        cur = files[fi]
        raw = read_entry(cur["data"])
        if raw is None:
            st.error("This dashboard is no longer available.")
            return
        log_access("opened dashboard", {"id": cur_item["id"], "file_name": cur_item["file_name"]}, cur["file_name"])
        render(raw, cur["file_name"], theme)
        return

    if not parsed:                                            # admin with nothing selected yet
        _title("🌡️ Shift-wise Temperature &amp; Humidity Dashboard",
               "1) Upload one or more Excel / CSV files &nbsp; 2) Press Upload and enter the dashboard name &nbsp; "
               "3) Confirm the name and press Upload.")
        return
    if len(parsed) > 1:
        pick = st.sidebar.selectbox("Preview file", [n for n, _ in parsed], key="prev_file")
        render(dict(parsed)[pick], pick, theme)
    else:
        render(parsed[0][1], parsed[0][0], theme)


if __name__ == "__main__":
    main()