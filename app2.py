"""UPI Fraud Alerts dashboard, filtering on individual alert rules.

An alert rule cell can list several comma-separated rules ("High Velocity, Geo Mismatch").
This version splits each cell, so the Alert rule filter offers every rule on its own.
Totals always count each row once. Views grouped by rule credit a row's counts to every
rule it lists, so their per-rule figures overlap and can add up to more than the total.

Run with:  streamlit run app2.py
"""
import importlib.util
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

DATA_FILE = Path(__file__).parent / "upi fraud transaction alerts dashboard.xlsx"

WINDOWS = {
    "7_10am": "7–10 am",
    "10am_6pm": "10 am–6 pm",
    "6_10pm": "6–10 pm",
    "10pm_7am": "10 pm–7 am",
}
COLUMNS = (
    ["month", "date", "txn_source", "txn_status", "txn_type", "device", "si_flag", "alert_rule"]
    + [f"{m}_{w}" for m in ("txn", "alerts", "fraud", "fpr") for w in ["total", *WINDOWS]]
)
SEGMENT_COLS = ["txn_source", "txn_status", "txn_type", "device", "si_flag"]


# ---------- data ----------

def split_rules(cell) -> list[str]:
    """"A, B,C" -> ["A", "B", "C"]; blanks and repeats dropped; empty cell -> ["Unassigned"]."""
    if cell is None or (isinstance(cell, float) and pd.isna(cell)):
        return ["Unassigned"]
    parts = [p.strip() for p in str(cell).split(",")]
    return list(dict.fromkeys(p for p in parts if p)) or ["Unassigned"]


@st.cache_data
def load_data(path: Path, mtime: float) -> pd.DataFrame:
    """Read the sheet and give its columns short, consistent names (by position)."""
    df = pd.read_excel(path, sheet_name=0)
    if df.shape[1] != len(COLUMNS):
        raise ValueError(f"Expected {len(COLUMNS)} columns, found {df.shape[1]}.")
    df.columns = COLUMNS
    df["date"] = pd.to_datetime(df["date"]).dt.normalize()
    df["month"] = df["month"].astype(str)
    num = [c for c in COLUMNS[8:] if not c.startswith("fpr")]
    df[num] = df[num].apply(pd.to_numeric, errors="coerce").fillna(0)
    df["rules"] = df["alert_rule"].apply(split_rules)
    df["alert_rule"] = df["rules"].str.join(", ")
    return df


def summarise(df: pd.DataFrame) -> dict:
    txn, alerts, fraud = df["txn_total"].sum(), df["alerts_total"].sum(), df["fraud_total"].sum()
    return {
        "txn": txn,
        "alerts": alerts,
        "fraud": fraud,
        "alert_rate": alerts / txn if txn else None,
        "fpr": (alerts - fraud) / alerts if alerts else None,
    }


def add_rates(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["alert_rate"] = (df["alerts"] / df["txn"]).where(df["txn"] > 0)
    df["fpr"] = ((df["alerts"] - df["fraud"]) / df["alerts"]).where(df["alerts"] > 0)
    df["precision"] = (df["fraud"] / df["alerts"]).where(df["alerts"] > 0)
    return df


def group(df: pd.DataFrame, by) -> pd.DataFrame:
    g = df.groupby(by, as_index=False).agg(
        txn=("txn_total", "sum"), alerts=("alerts_total", "sum"), fraud=("fraud_total", "sum")
    )
    return add_rates(g)


def by_window(df: pd.DataFrame) -> pd.DataFrame:
    rows = [
        {"window": label, "txn": df[f"txn_{k}"].sum(), "alerts": df[f"alerts_{k}"].sum(), "fraud": df[f"fraud_{k}"].sum()}
        for k, label in WINDOWS.items()
    ]
    return add_rates(pd.DataFrame(rows))


METRICS = {"Total transactions": "txn", "Alerts": "alerts", "Fraud": "fraud", "FPR": "fpr"}


def overall_table(df: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    """Sum every count column over all dates for each group, plus a grand-total row.

    FPR columns are recomputed from the summed alerts and fraud, not averaged.
    """
    keys = ["total", *WINDOWS]
    counts = [f"{m}_{k}" for m in ("txn", "alerts", "fraud") for k in keys]
    if by:
        g = for_group(df, by).groupby(by, as_index=False)[counts].sum()
        total = pd.DataFrame([{**{c: "" for c in by}, by[0]: "All", **df[counts].sum().to_dict()}])
        g = pd.concat([g, total], ignore_index=True)
    else:
        g = pd.DataFrame([{**df[counts].sum().to_dict()}])
    for k in keys:
        a, f = g[f"alerts_{k}"], g[f"fraud_{k}"]
        g[f"fpr_{k}"] = ((a - f) / a).where(a > 0)
    return g


# ---------- formatting ----------

def fmt_int(n):
    return "—" if n is None else f"{n:,.0f}"


def fmt_pct(n, d=1):
    return "—" if n is None or pd.isna(n) else f"{n:.{d}%}"


def delta_text(cur, prev, is_rate):
    if cur is None or prev is None:
        return None
    if is_rate:
        return f"{(cur - prev) * 100:+.2f} pts"
    return f"{(cur - prev) / prev:+.1%}" if prev else None


# ---------- page ----------

st.set_page_config(page_title="UPI Fraud Alerts", page_icon="🛡️", layout="wide")

if not DATA_FILE.exists():
    st.error(f"Data file not found: {DATA_FILE.name}. Put it next to app.py.")
    st.stop()

try:
    data = load_data(DATA_FILE, DATA_FILE.stat().st_mtime)
except Exception as e:  # noqa: BLE001
    st.error(f"Could not read {DATA_FILE.name}: {e}")
    st.stop()

# Sidebar filters
st.sidebar.header("Filters")
dmin, dmax = data["date"].min().date(), data["date"].max().date()
date_range = st.sidebar.date_input("Date range", (dmin, dmax), min_value=dmin, max_value=dmax)
if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
    start, end = date_range
else:
    start = end = date_range[0] if isinstance(date_range, (list, tuple)) else date_range


def multi(label, col):
    opts = sorted(data[col].dropna().unique())
    return st.sidebar.multiselect(label, opts, default=opts)


f_src = multi("Source", "txn_source")
f_status = multi("Status", "txn_status")
f_type = multi("Type", "txn_type")
f_device = multi("Device", "device")
f_si = multi("SI flag", "si_flag")
ALL_RULES = sorted({r for rs in data["rules"] for r in rs})
f_rule = st.sidebar.multiselect("Alert rule", ALL_RULES, default=ALL_RULES,
                                help="Each rule is listed once, even when a cell holds several.")
rule_match = st.sidebar.radio(
    "Rows must have", ["Any of the selected rules", "All of the selected rules"], key="rule_match",
    help="A row can list several rules. 'Any' keeps it if one of them is selected; "
         "'All' keeps it only if it lists every selected rule.",
)


def rule_mask(frame: pd.DataFrame) -> pd.Series:
    """True for rows whose rule list matches the Alert rule filter."""
    sel = set(f_rule)
    if not sel:
        return pd.Series(False, index=frame.index)
    if rule_match.startswith("All"):
        return frame["rules"].apply(lambda rs: sel.issubset(rs))
    return frame["rules"].apply(lambda rs: not sel.isdisjoint(rs))


def rule_split(frame: pd.DataFrame) -> pd.DataFrame:
    """One row per (row, selected rule): alert_rule becomes a single rule. Counts repeat across rules."""
    out = frame.explode("rules")
    out = out[out["rules"].isin(f_rule)].copy()
    out["alert_rule"] = out["rules"]
    return out


def for_group(frame: pd.DataFrame, by) -> pd.DataFrame:
    """Rows to group: split by rule only when grouping by alert rule."""
    by = [by] if isinstance(by, str) else list(by)
    return rule_split(frame) if "alert_rule" in by else frame


RULE_OVERLAP_NOTE = ("Grouped by individual rule: a row that lists several rules counts towards each of them, "
                     "so per-rule figures overlap and can add up to more than the total.")

df = data[
    data["date"].between(pd.Timestamp(start), pd.Timestamp(end))
    & data["txn_source"].isin(f_src)
    & data["txn_status"].isin(f_status)
    & data["txn_type"].isin(f_type)
    & data["device"].isin(f_device)
    & data["si_flag"].isin(f_si)
    & rule_mask(data)
]

st.title("UPI Fraud Alerts")

if df.empty:
    st.warning("No rows match these filters. Widen the date range, add values back in the sidebar, "
               "or switch the rule match to 'Any of the selected rules'.")
    st.stop()

tab_dash, tab_overall, tab_device, tab_type, tab_tree, tab_time, tab_mom = st.tabs(
    ["Dashboard", "Overall table", "Device summary", "Txn type summary", "Tree view", "Time windows",
     "Month vs month"]
)

with tab_dash:
    tot = summarise(df)
    win = by_window(df)
    top_win = win.loc[win["alert_rate"].idxmax(), "window"] if win["alert_rate"].notna().any() else "—"
    st.markdown(
        f"From **{df['date'].min():%d %b} to {df['date'].max():%d %b %Y}**, the rules raised "
        f"**{fmt_int(tot['alerts'])}** alerts on **{fmt_int(tot['txn'])}** transactions. "
        f"**{fmt_int(tot['fraud'])}** were confirmed fraud, so **{fmt_pct(tot['fpr'])}** of alerts were false positives. "
        f"The **{top_win}** window has the highest alert rate."
    )

    # KPIs: last 7 days in view vs the 7 before
    dates = sorted(df["date"].unique())
    cur_dates, prev_dates = dates[-7:], dates[-14:-7]
    cur = summarise(df[df["date"].isin(cur_dates)])
    prev = summarise(df[df["date"].isin(prev_dates)]) if len(prev_dates) == 7 else None

    st.caption(
        f"Last 7 days in view: {pd.Timestamp(cur_dates[0]):%d %b} to {pd.Timestamp(cur_dates[-1]):%d %b}"
        + (", compared with the 7 days before" if prev else " (not enough earlier days to compare)")
    )
    k = st.columns(5)
    cards = [
        ("Transactions", "txn", fmt_int, False, "off"),
        ("Alerts raised", "alerts", fmt_int, False, "inverse"),
        ("Confirmed fraud", "fraud", fmt_int, False, "inverse"),
        ("Alert rate", "alert_rate", lambda v: fmt_pct(v, 2), True, "inverse"),
        ("False positive rate", "fpr", fmt_pct, True, "inverse"),
    ]
    for col, (label, key, f, is_rate, dcolor) in zip(k, cards):
        col.metric(label, f(cur[key]), delta_text(cur[key], prev[key], is_rate) if prev else None, delta_color=dcolor)

    # Daily trends
    daily = group(df, "date")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Daily alerts and confirmed fraud")
        fig = go.Figure()
        fig.add_scatter(x=daily["date"], y=daily["alerts"], name="Alerts", mode="lines+markers")
        fig.add_scatter(x=daily["date"], y=daily["fraud"], name="Confirmed fraud", mode="lines+markers")
        fig.update_layout(height=340, margin=dict(l=10, r=10, t=10, b=10), hovermode="x unified",
                          legend=dict(orientation="h", y=1.1))
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader("Daily false positive rate")
        fig = px.line(daily, x="date", y="fpr", markers=True)
        fig.update_layout(height=340, margin=dict(l=10, r=10, t=10, b=10), yaxis_tickformat=".0%",
                          yaxis_title=None, xaxis_title=None)
        fig.update_traces(hovertemplate="%{x|%d %b %Y}<br>FPR %{y:.1%}<extra></extra>")
        st.plotly_chart(fig, width="stretch")

    # Time of day and rules
    c3, c4 = st.columns(2)
    with c3:
        st.subheader("Risk by time of day")
        long = win.melt(id_vars="window", value_vars=["alert_rate", "fpr"], var_name="metric", value_name="value")
        long["metric"] = long["metric"].map({"alert_rate": "Alert rate", "fpr": "False positive rate"})
        fig = px.bar(long, x="value", y="window", color="metric", orientation="h", barmode="group",
                     facet_col="metric", text_auto=".2%",
                     category_orders={"window": list(WINDOWS.values())})
        fig.update_xaxes(matches=None, tickformat=".1%", title=None)
        fig.for_each_annotation(lambda a: a.update(text=a.text.split("=")[-1]))
        fig.update_layout(height=340, margin=dict(l=10, r=10, t=30, b=10), showlegend=False, yaxis_title=None)
        st.plotly_chart(fig, width="stretch")
    with c4:
        st.subheader("Alert rules")
        st.caption(RULE_OVERLAP_NOTE)
        rules = group(rule_split(df), "alert_rule").sort_values("alerts", ascending=False)
        rules["rows"] = rule_split(df).groupby("alert_rule").size().reindex(rules["alert_rule"]).values
        st.dataframe(
            rules[["alert_rule", "rows", "alerts", "fraud", "precision", "fpr"]],
            hide_index=True, width="stretch",
            column_config={
                "alert_rule": "Rule",
                "rows": st.column_config.NumberColumn("Rows", format="%d", help="Rows that list this rule"),
                "alerts": st.column_config.NumberColumn("Alerts", format="%d"),
                "fraud": st.column_config.NumberColumn("Fraud", format="%d"),
                "precision": st.column_config.ProgressColumn("Precision", format="%.3f", min_value=0, max_value=1),
                "fpr": st.column_config.NumberColumn("FPR", format="%.3f"),
            },
        )

    # Segments
    st.subheader("Segments")
    st.caption("Every source, status, type, device and SI combination in view, highest alert rate first")
    seg = group(df, SEGMENT_COLS).sort_values("alert_rate", ascending=False)
    st.dataframe(
        seg[SEGMENT_COLS + ["txn", "alerts", "fraud", "alert_rate", "fpr"]],
        hide_index=True, width="stretch",
        column_config={
            "txn_source": "Source", "txn_status": "Status", "txn_type": "Type", "device": "Device", "si_flag": "SI flag",
            "txn": st.column_config.NumberColumn("Transactions", format="%d"),
            "alerts": st.column_config.NumberColumn("Alerts", format="%d"),
            "fraud": st.column_config.NumberColumn("Fraud", format="%d"),
            "alert_rate": st.column_config.NumberColumn("Alert rate", format="%.4f"),
            "fpr": st.column_config.NumberColumn("FPR", format="%.3f"),
        },
    )

    with st.expander("Rows in view"):
        st.dataframe(df.drop(columns="rules"), hide_index=True, width="stretch")
        st.download_button("Download rows as CSV", df.drop(columns="rules").to_csv(index=False).encode("utf-8"),
                           file_name="upi_alerts_filtered.csv", mime="text/csv")

    with st.expander("How the numbers are worked out"):
        st.markdown(
            "- **Alert rate**: alerts ÷ transactions.\n"
            "- **False positive rate (FPR)**: alerts that were not confirmed fraud ÷ all alerts.\n"
            "- **Precision**: confirmed fraud ÷ alerts (1 − FPR).\n"
            "- **Rates are recomputed from summed counts**, not averaged from the sheet's FPR columns.\n"
            "- **Alert rules**: a cell can list several comma-separated rules. The filter keeps rows with any "
            "(or all) of the selected rules. Per-rule views credit a row to each rule it lists, so they overlap.\n"
            "- **Data**: sample rows in the Excel file, 1 Oct to 23 Nov 2026."
        )

# ---------- Overall table tab ----------

with tab_overall:
    st.subheader("Overall totals across all dates")
    st.caption(
        f"Each column is summed over every date in view ({df['date'].min():%d %b} to {df['date'].max():%d %b %Y}). "
        "FPR is recomputed from the summed alerts and fraud."
    )

    oc1, oc2 = st.columns([2, 3])
    with oc1:
        shown = st.multiselect(
            "Show metrics", list(METRICS), default=list(METRICS), key="overall_metrics",
            help="Pick which column groups appear in the table.",
        )
    with oc2:
        group_labels = {"Source": "txn_source", "Status": "txn_status", "Type": "txn_type",
                        "Device": "device", "SI flag": "si_flag", "Alert rule": "alert_rule"}
        group_by = st.multiselect(
            "Group rows by", list(group_labels), default=["Source", "Status", "Type", "Device", "SI flag"],
            key="overall_group", help="Leave empty for a single grand-total row.",
        )

    if not shown:
        st.info("Pick at least one metric to show.")
    else:
        by = [group_labels[g] for g in group_by]
        table = overall_table(df, by)
        if "alert_rule" in by:
            st.caption(RULE_OVERLAP_NOTE + " The All row counts each row once.")

        window_names = {"total": "Total", **WINDOWS}
        cols, config = list(by), {}
        for label, prefix in METRICS.items():
            if label not in shown:
                continue
            short = {"txn": "Txn", "alerts": "Alerts", "fraud": "Fraud", "fpr": "FPR"}[prefix]
            for k, wname in window_names.items():
                c = f"{prefix}_{k}"
                cols.append(c)
                title = f"{short} · {wname}"
                config[c] = (st.column_config.NumberColumn(title, format="percent")
                             if prefix == "fpr" else st.column_config.NumberColumn(title, format="localized"))
        for c, lbl in {v: k for k, v in group_labels.items()}.items():
            config[c] = lbl

        view = table[cols]
        is_total = (table[by[0]] == "All") if by else pd.Series(True, index=table.index)
        st.dataframe(
            view.style.apply(lambda r: ["font-weight: bold" if is_total[r.name] else "" for _ in r], axis=1),
            hide_index=True, width="stretch", column_config=config,
        )
        st.download_button("Download table as CSV", view.to_csv(index=False).encode("utf-8"),
                           file_name="upi_alerts_overall.csv", mime="text/csv", key="overall_dl")

# ---------- Segment summary tabs (device, txn type) ----------

SPLIT_LABELS = {"Source": "txn_source", "Status": "txn_status", "Type": "txn_type", "Device": "device",
                "SI flag": "si_flag", "Alert rule": "alert_rule"}
COL_LABELS = {v: k for k, v in SPLIT_LABELS.items()}


def segment_summary(df: pd.DataFrame, col: str, title: str, key: str) -> None:
    """Cards, trends, time-of-day and a breakdown table comparing the values of one column."""
    st.subheader(title)
    values = sorted(df[col].unique())
    seg = group(df, col).set_index(col)
    total_txn = seg["txn"].sum()
    st.caption(
        f"{' vs '.join(values)} over {df['date'].min():%d %b} to {df['date'].max():%d %b %Y}, "
        "with the sidebar filters applied."
    )

    # One column of cards per value
    for c, v in zip(st.columns(len(values)), values):
        r = seg.loc[v]
        with c.container(border=True):
            st.markdown(f"#### {v}")
            a, b, cc = st.columns(3)
            a.metric("Transactions", fmt_int(r["txn"]), f"{r['txn'] / total_txn:.1%} of all", delta_color="off")
            b.metric("Alerts", fmt_int(r["alerts"]))
            cc.metric("Confirmed fraud", fmt_int(r["fraud"]))
            a2, b2, c2 = st.columns(3)
            a2.metric("Alert rate", fmt_pct(r["alert_rate"], 2))
            b2.metric("False positive rate", fmt_pct(r["fpr"]))
            c2.metric("Precision", fmt_pct(r["precision"]))

    if len(values) == 2:
        hi, lo = seg["alert_rate"].idxmax(), seg["alert_rate"].idxmin()
        if hi != lo:
            ratio = seg.loc[hi, "alert_rate"] / seg.loc[lo, "alert_rate"]
            st.markdown(
                f"**{hi}** is alerted **{ratio:.2f}x** as often as **{lo}** per transaction; "
                f"its false positive rate is **{fmt_pct(seg.loc[hi, 'fpr'])}** against **{fmt_pct(seg.loc[lo, 'fpr'])}**."
            )

    layout = dict(height=320, margin=dict(l=10, r=10, t=10, b=10), yaxis_title=None, xaxis_title=None, legend_title=None)

    # Daily trends
    daily_seg = group(df, ["date", col])
    d1, d2 = st.columns(2)
    with d1:
        st.markdown(f"**Daily alert rate by {title.split()[0].lower()}**")
        fig = px.line(daily_seg, x="date", y="alert_rate", color=col, markers=True)
        fig.update_layout(**layout, yaxis_tickformat=".2%", hovermode="x unified")
        st.plotly_chart(fig, width="stretch", key=f"{key}_daily_rate")
    with d2:
        st.markdown(f"**Daily false positive rate by {title.split()[0].lower()}**")
        fig = px.line(daily_seg, x="date", y="fpr", color=col, markers=True)
        fig.update_layout(**layout, yaxis_tickformat=".0%", hovermode="x unified")
        st.plotly_chart(fig, width="stretch", key=f"{key}_daily_fpr")

    # Time of day
    win_seg = pd.concat([by_window(df[df[col] == v]).assign(**{col: v}) for v in values], ignore_index=True)
    order = {"window": list(WINDOWS.values())}
    w1, w2 = st.columns(2)
    with w1:
        st.markdown("**Alert rate by time of day**")
        fig = px.bar(win_seg, x="window", y="alert_rate", color=col, barmode="group", text_auto=".2%", category_orders=order)
        fig.update_layout(**layout, yaxis_tickformat=".1%")
        st.plotly_chart(fig, width="stretch", key=f"{key}_win_rate")
    with w2:
        st.markdown("**False positive rate by time of day**")
        fig = px.bar(win_seg, x="window", y="fpr", color=col, barmode="group", text_auto=".1%", category_orders=order)
        fig.update_layout(**layout, yaxis_tickformat=".0%")
        st.plotly_chart(fig, width="stretch", key=f"{key}_win_fpr")

    # Breakdown table
    st.markdown(f"**Breakdown by {title.split()[0].lower()}**")
    splits = {k: v for k, v in SPLIT_LABELS.items() if v != col}
    split = st.selectbox(f"Split each {COL_LABELS[col].lower()} by", ["None", *splits], key=f"{key}_split")
    by = [col] + ([splits[split]] if split != "None" else [])
    if "alert_rule" in by:
        st.caption(RULE_OVERLAP_NOTE)
    bd = group(for_group(df, by), by)
    bd["txn_share"] = bd["txn"] / bd.groupby(col)["txn"].transform("sum")
    st.dataframe(
        bd[by + ["txn", "txn_share", "alerts", "fraud", "alert_rate", "fpr", "precision"]],
        hide_index=True, width="stretch",
        column_config={
            **COL_LABELS,
            "txn": st.column_config.NumberColumn("Transactions", format="localized"),
            "txn_share": st.column_config.NumberColumn(f"Share of {COL_LABELS[col].lower()} txns", format="percent"),
            "alerts": st.column_config.NumberColumn("Alerts", format="localized"),
            "fraud": st.column_config.NumberColumn("Fraud", format="localized"),
            "alert_rate": st.column_config.NumberColumn("Alert rate", format="percent"),
            "fpr": st.column_config.NumberColumn("FPR", format="percent"),
            "precision": st.column_config.NumberColumn("Precision", format="percent"),
        },
    )


with tab_device:
    segment_summary(df, "device", "Device summary", "device")

with tab_type:
    segment_summary(df, "txn_type", "Txn type summary", "ttype")


# ---------- Tree view tab ----------

def build_tree(df: pd.DataFrame, levels: list[str]) -> pd.DataFrame:
    """One row per node of the hierarchy (root, then every level), depth-first, with summed counts and rates."""
    nodes = []

    def walk(sub: pd.DataFrame, depth: int, node_id: str, parent: str, label: str):
        txn, alerts, fraud = sub["txn_total"].sum(), sub["alerts_total"].sum(), sub["fraud_total"].sum()
        nodes.append({
            "id": node_id, "parent": parent, "label": label, "depth": depth,
            "level": "All" if depth == 0 else COL_LABELS[levels[depth - 1]],
            "txn": txn, "alerts": alerts, "fraud": fraud,
            "alert_rate": alerts / txn if txn else None,
            "fpr": (alerts - fraud) / alerts if alerts else None,
            "leaf": depth == len(levels),
        })
        if depth < len(levels):
            for val, child in sub.groupby(levels[depth], sort=True):
                walk(child, depth + 1, f"{node_id}/{val}", node_id, str(val))

    walk(df, 0, "All", "", "All transactions")
    return pd.DataFrame(nodes)


with tab_tree:
    st.subheader("Tree view")
    st.caption("The data as a hierarchy. Each box or branch adds up the ones under it; "
               "rates are worked out from the summed counts at every level.")

    t1, t2, t3, t4 = st.columns([3, 1.2, 1.2, 1])
    with t1:
        level_names = st.multiselect(
            "Levels, top to bottom", list(SPLIT_LABELS),
            default=["Source", "Status", "Type", "Device", "SI flag"], key="tree_levels",
            help="The order you pick them in is the order of the tree.",
        )
    with t2:
        size_by = st.selectbox("Size by", ["Transactions", "Alerts", "Fraud"], index=1, key="tree_size")
    with t3:
        color_by = st.selectbox("Color by", ["False positive rate", "Alert rate"], key="tree_color")
    with t4:
        chart_kind = st.radio("Chart", ["Treemap", "Sunburst"], key="tree_kind")

    if not level_names:
        st.info("Pick at least one level for the tree.")
    else:
        levels = [SPLIT_LABELS[n] for n in level_names]
        tree = build_tree(for_group(df, levels), levels)
        if "alert_rule" in levels:
            st.caption(RULE_OVERLAP_NOTE + " Here the boxes above the rule level add up rule mentions too.")
        size_col = {"Transactions": "txn", "Alerts": "alerts", "Fraud": "fraud"}[size_by]
        color_col = {"False positive rate": "fpr", "Alert rate": "alert_rate"}[color_by]
        cfmt = ".1%" if color_col == "fpr" else ".2%"

        Chart = go.Treemap if chart_kind == "Treemap" else go.Sunburst
        fig = go.Figure(Chart(
            ids=tree["id"], labels=tree["label"], parents=tree["parent"], values=tree[size_col],
            branchvalues="total",
            marker=dict(colors=tree[color_col], colorscale="RdYlGn_r", showscale=True,
                        colorbar=dict(title=color_by, tickformat=cfmt)),
            customdata=tree[["level", "txn", "alerts", "fraud", "alert_rate", "fpr"]],
            hovertemplate=("<b>%{label}</b> (%{customdata[0]})<br>Transactions %{customdata[1]:,}"
                           "<br>Alerts %{customdata[2]:,}<br>Fraud %{customdata[3]:,}"
                           "<br>Alert rate %{customdata[4]:.2%}<br>FPR %{customdata[5]:.1%}<extra></extra>"),
            texttemplate="%{label}<br>%{value:,}",
            maxdepth=len(levels) + 1 if chart_kind == "Treemap" else 3,
        ))
        fig.update_layout(height=620, margin=dict(l=0, r=0, t=10, b=0))
        st.plotly_chart(fig, width="stretch", key="tree_chart")
        st.caption(f"Box size is {size_by.lower()}; color is {color_by.lower()} (green is lower, red is higher). "
                   "Click a box to zoom in, and the top bar to zoom out.")

        st.markdown("**Tree table**")
        max_depth = st.slider("Show levels down to", 1, len(levels), len(levels), key="tree_depth") if len(levels) > 1 else 1
        shown = tree[tree["depth"] <= max_depth].copy()
        shown["node"] = shown.apply(
            lambda r: r["label"] if r["depth"] == 0 else ("\u2003" * (r["depth"] - 1)) + "└ " + r["label"], axis=1)
        st.dataframe(
            shown[["node", "level", "txn", "alerts", "fraud", "alert_rate", "fpr"]],
            hide_index=True, width="stretch", height=min(38 * (len(shown) + 1), 700),
            column_config={
                "node": st.column_config.TextColumn("Node", width="large"),
                "level": "Level",
                "txn": st.column_config.NumberColumn("Transactions", format="localized"),
                "alerts": st.column_config.NumberColumn("Alerts", format="localized"),
                "fraud": st.column_config.NumberColumn("Fraud", format="localized"),
                "alert_rate": st.column_config.NumberColumn("Alert rate", format="percent"),
                "fpr": st.column_config.NumberColumn("FPR", format="percent"),
            },
        )


# ---------- Time windows tab ----------

WINDOW_HOURS = {"7–10 am": 3, "10 am–6 pm": 8, "6–10 pm": 4, "10 pm–7 am": 9}
WINDOW_ORDER = list(WINDOWS.values())
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
RATE_COLS = ("alert_rate", "fpr")


def to_long(df: pd.DataFrame) -> pd.DataFrame:
    """One row per sheet row and time window, with that window's txn, alerts and fraud."""
    keep = ["date", *SEGMENT_COLS, "alert_rule", "rules"]
    parts = [
        df[keep].assign(window=label, txn=df[f"txn_{k}"], alerts=df[f"alerts_{k}"], fraud=df[f"fraud_{k}"])
        for k, label in WINDOWS.items()
    ]
    out = pd.concat(parts, ignore_index=True)
    out["window"] = pd.Categorical(out["window"], WINDOW_ORDER, ordered=True)
    out["weekday"] = pd.Categorical(out["date"].dt.strftime("%a"), WEEKDAYS, ordered=True)
    return out


def group_long(long: pd.DataFrame, by) -> pd.DataFrame:
    g = long.groupby(by, as_index=False, observed=True)[["txn", "alerts", "fraud"]].sum()
    return add_rates(g)


with tab_time:
    st.subheader("Time windows")
    long = to_long(df)
    n_days = df["date"].nunique()
    win_tot = group_long(long, "window")
    win_tot["window"] = win_tot["window"].astype(str)
    win_tot["hours"] = win_tot["window"].map(WINDOW_HOURS)
    win_tot["txn_per_hour"] = win_tot["txn"] / win_tot["hours"] / n_days
    for m in ("txn", "alerts", "fraud"):
        win_tot[f"{m}_share"] = win_tot[m] / win_tot[m].sum()

    worst = win_tot.loc[win_tot["alert_rate"].idxmax()]
    busiest = win_tot.loc[win_tot["txn_per_hour"].idxmax()]
    st.markdown(
        f"**{busiest['window']}** is the busiest window at **{fmt_int(busiest['txn_per_hour'])}** transactions an hour. "
        f"**{worst['window']}** is the riskiest: **{fmt_pct(worst['alert_rate'], 2)}** of its transactions raise an alert, "
        f"and it holds **{fmt_pct(worst['fraud_share'])}** of all confirmed fraud with only "
        f"**{fmt_pct(worst['txn_share'])}** of transactions."
    )

    # Summary cards
    for c, (_, r) in zip(st.columns(4), win_tot.iterrows()):
        with c.container(border=True):
            st.markdown(f"#### {r['window']}")
            st.caption(f"{r['hours']} hours · {fmt_int(r['txn_per_hour'])} txns an hour")
            st.metric("Transactions", fmt_int(r["txn"]), f"{r['txn_share']:.1%} of all", delta_color="off")
            st.metric("Alerts", fmt_int(r["alerts"]), f"{r['alerts_share']:.1%} of all", delta_color="off")
            st.metric("Confirmed fraud", fmt_int(r["fraud"]), f"{r['fraud_share']:.1%} of all", delta_color="off")
            st.metric("Alert rate", fmt_pct(r["alert_rate"], 2))
            st.metric("False positive rate", fmt_pct(r["fpr"]))

    layout = dict(margin=dict(l=10, r=10, t=10, b=10), xaxis_title=None, yaxis_title=None, legend_title=None)

    # Share of the day
    s1, s2 = st.columns(2)
    with s1:
        st.markdown("**Share of transactions, alerts and fraud by window**")
        share = win_tot.melt(id_vars="window", value_vars=["txn_share", "alerts_share", "fraud_share"],
                             var_name="measure", value_name="share")
        share["measure"] = share["measure"].map({"txn_share": "Transactions", "alerts_share": "Alerts",
                                                 "fraud_share": "Confirmed fraud"})
        fig = px.bar(share, x="share", y="measure", color="window", orientation="h", text_auto=".0%",
                     category_orders={"window": WINDOW_ORDER, "measure": ["Transactions", "Alerts", "Confirmed fraud"]})
        fig.update_layout(**layout, height=300, xaxis_tickformat=".0%", legend=dict(orientation="h", y=-0.2))
        st.plotly_chart(fig, width="stretch", key="time_share")
    with s2:
        st.markdown("**Transactions per hour by window**")
        fig = px.bar(win_tot, x="window", y="txn_per_hour", text_auto=",.0f", category_orders={"window": WINDOW_ORDER})
        fig.update_layout(**layout, height=300)
        fig.update_traces(hovertemplate="%{x}<br>%{y:,.0f} txns an hour<extra></extra>")
        st.plotly_chart(fig, width="stretch", key="time_per_hour")

    # Detailed view
    st.markdown("### Detailed view")
    dc1, dc2 = st.columns(2)
    with dc1:
        metric = st.selectbox("Metric", ["Alert rate", "False positive rate", "Transactions", "Alerts", "Fraud"],
                              key="time_metric")
    with dc2:
        windows_pick = st.multiselect("Windows", WINDOW_ORDER, default=WINDOW_ORDER, key="time_windows")
    mcol = {"Alert rate": "alert_rate", "False positive rate": "fpr", "Transactions": "txn",
            "Alerts": "alerts", "Fraud": "fraud"}[metric]
    is_rate = mcol in RATE_COLS
    mfmt = ".2%" if mcol == "alert_rate" else ".1%" if mcol == "fpr" else ",.0f"
    tickfmt = mfmt if is_rate else ","
    cscale = "RdYlGn_r" if is_rate else "Blues"
    picked = [w for w in WINDOW_ORDER if w in windows_pick]
    lw = long[long["window"].isin(picked)]

    if lw.empty:
        st.info("Pick at least one window.")
    else:
        daily_w = group_long(lw, ["date", "window"])
        daily_w["window"] = daily_w["window"].astype(str)
        st.markdown(f"**Daily {metric.lower()} by window**")
        fig = px.line(daily_w, x="date", y=mcol, color="window", markers=True, category_orders={"window": WINDOW_ORDER})
        fig.update_layout(**layout, height=340, yaxis_tickformat=tickfmt, hovermode="x unified")
        st.plotly_chart(fig, width="stretch", key="time_daily")

        h1, h2 = st.columns(2)
        with h1:
            st.markdown(f"**{metric} by date and window**")
            hm = daily_w.pivot(index="window", columns="date", values=mcol).reindex(picked)
            fig = px.imshow(hm, aspect="auto", color_continuous_scale=cscale, labels=dict(color=metric, x="", y=""))
            fig.update_layout(margin=dict(l=10, r=10, t=10, b=10), height=300, coloraxis_colorbar=dict(tickformat=tickfmt))
            fig.update_traces(hovertemplate="%{x|%d %b %Y}<br>%{y}<br>" + metric + " %{z:" + mfmt + "}<extra></extra>")
            st.plotly_chart(fig, width="stretch", key="time_heat_date")
        with h2:
            st.markdown(f"**{metric} by weekday and window**")
            wk = group_long(lw, ["weekday", "window"])
            wk["weekday"], wk["window"] = wk["weekday"].astype(str), wk["window"].astype(str)
            if not is_rate:
                # average per day, since each weekday appears a different number of times
                ndays = lw.groupby("weekday", observed=True)["date"].nunique()
                ndays.index = ndays.index.astype(str)
                wk[mcol] = wk[mcol] / wk["weekday"].map(ndays)
            hm2 = wk.pivot(index="window", columns="weekday", values=mcol).reindex(
                index=picked, columns=[d for d in WEEKDAYS if d in set(wk["weekday"])])
            fig = px.imshow(hm2, aspect="auto", text_auto=mfmt, color_continuous_scale=cscale,
                            labels=dict(color=metric, x="", y=""))
            fig.update_layout(margin=dict(l=10, r=10, t=10, b=10), height=300, coloraxis_colorbar=dict(tickformat=tickfmt))
            st.plotly_chart(fig, width="stretch", key="time_heat_week")
            if not is_rate:
                st.caption("Counts here are averages per day, since each weekday appears a different number of times.")

        # Window x segment breakdown
        st.markdown("**Windows broken down by segment**")
        seg_pick = st.selectbox("Break down by", list(SPLIT_LABELS), index=3, key="time_split")
        scol = SPLIT_LABELS[seg_pick]
        if scol == "alert_rule":
            st.caption(RULE_OVERLAP_NOTE)
            lr = to_long(rule_split(df))
            bd = group_long(lr[lr["window"].isin(picked)], ["window", scol])
        else:
            bd = group_long(lw, ["window", scol])
        bd["window"] = bd["window"].astype(str)
        piv = bd.pivot(index=scol, columns="window", values=mcol)
        piv = piv[[w for w in picked if w in piv.columns]]
        piv.index.name = seg_pick
        pyfmt = "{:.2%}" if mcol == "alert_rate" else "{:.1%}" if mcol == "fpr" else "{:,.0f}"
        styled = piv.style.format(pyfmt)
        if importlib.util.find_spec("matplotlib"):  # background_gradient needs matplotlib
            styled = styled.background_gradient(cmap=cscale, axis=None)
        st.dataframe(styled, width="stretch")

        # Full detail table
        with st.expander("Every date and window (detail rows)"):
            det = daily_w.sort_values(["date", "window"], key=lambda s: s.map(WINDOW_ORDER.index) if s.name == "window" else s).copy()
            det["date"] = det["date"].dt.date
            st.dataframe(
                det[["date", "window", "txn", "alerts", "fraud", "alert_rate", "fpr", "precision"]],
                hide_index=True, width="stretch",
                column_config={
                    "date": "Date", "window": "Window",
                    "txn": st.column_config.NumberColumn("Transactions", format="localized"),
                    "alerts": st.column_config.NumberColumn("Alerts", format="localized"),
                    "fraud": st.column_config.NumberColumn("Fraud", format="localized"),
                    "alert_rate": st.column_config.NumberColumn("Alert rate", format="percent"),
                    "fpr": st.column_config.NumberColumn("FPR", format="percent"),
                    "precision": st.column_config.NumberColumn("Precision", format="percent"),
                },
            )
            st.download_button("Download detail as CSV", det.to_csv(index=False).encode("utf-8"),
                               file_name="upi_alerts_by_window.csv", mime="text/csv", key="time_dl")


# ---------- Month vs month tab ----------

MOM_METRICS = {
    "Transactions": ("txn", False), "Alerts": ("alerts", False), "Fraud": ("fraud", False),
    "Alert rate": ("alert_rate", True), "False positive rate": ("fpr", True),
}

with tab_mom:
    st.subheader("Month vs month, date by date")

    # Same segment filters as the sidebar, but not the date range: both months are needed.
    seg_df = data[
        data["txn_source"].isin(f_src) & data["txn_status"].isin(f_status) & data["txn_type"].isin(f_type)
        & data["device"].isin(f_device) & data["si_flag"].isin(f_si) & rule_mask(data)
    ]
    months = sorted(seg_df["month"].unique())

    if len(months) < 2:
        st.info("This comparison needs at least two months of data for the selected filters.")
    else:
        label = lambda m: pd.Period(m).strftime("%b %Y")
        mc1, mc2, mc3 = st.columns(3)
        with mc1:
            this_m = st.selectbox("This month", months[::-1], index=0, format_func=label, key="mom_this")
        with mc2:
            earlier = [m for m in months if m < this_m] or [m for m in months if m != this_m]
            last_m = st.selectbox("Compare with", earlier[::-1], index=0, format_func=label, key="mom_last")
        with mc3:
            metric = st.selectbox("Metric", list(MOM_METRICS), index=1, key="mom_metric")
        mcol, is_rate = MOM_METRICS[metric]
        mfmt = (lambda v: fmt_pct(v, 2)) if mcol == "alert_rate" else fmt_pct if is_rate else fmt_int
        st.caption("Uses the sidebar's segment filters. The sidebar date range is ignored here, "
                   "since both whole months are needed.")

        def by_day(m):
            g = group(seg_df[seg_df["month"] == m], "date")
            g["day"] = g["date"].dt.day
            return g

        cur, prev = by_day(this_m), by_day(last_m)
        days_cur = int(cur["day"].max())

        # Month-to-date: same day numbers in both months
        mtd_cur = summarise(seg_df[(seg_df["month"] == this_m)])
        mtd_prev = summarise(seg_df[(seg_df["month"] == last_m) & (seg_df["date"].dt.day <= days_cur)])
        full_prev = summarise(seg_df[seg_df["month"] == last_m])
        st.markdown(
            f"**{label(this_m)}** has data for days 1–{days_cur}. Cards compare them with days 1–{days_cur} "
            f"of **{label(last_m)}**, so both sides cover the same number of days."
        )
        cards = st.columns(5)
        for c, (name, (key, rate)) in zip(cards, MOM_METRICS.items()):
            f = (lambda v: fmt_pct(v, 2)) if key == "alert_rate" else fmt_pct if rate else fmt_int
            c.metric(name, f(mtd_cur[key]), delta_text(mtd_cur[key], mtd_prev[key], rate),
                     delta_color="off" if key == "txn" else "inverse",
                     help=f"{label(last_m)} days 1–{days_cur}: {f(mtd_prev[key])} · whole month: {f(full_prev[key])}")

        # Join on day of month
        both = prev[["day", "date", mcol]].merge(cur[["day", "date", mcol]], on="day", how="outer",
                                                 suffixes=("_last", "_this")).sort_values("day")
        both["change"] = both[f"{mcol}_this"] - both[f"{mcol}_last"]
        both["pct_change"] = (both["change"] / both[f"{mcol}_last"]).where(both[f"{mcol}_last"] != 0)

        layout = dict(margin=dict(l=10, r=10, t=10, b=10), legend_title=None, hovermode="x unified")
        tickfmt = ".2%" if mcol == "alert_rate" else ".0%" if is_rate else ","
        hfmt = ".2%" if mcol == "alert_rate" else ".1%" if is_rate else ",.0f"

        g1, g2 = st.columns(2)
        with g1:
            st.markdown(f"**Daily {metric.lower()}: {label(this_m)} vs {label(last_m)}**")
            fig = go.Figure()
            fig.add_scatter(x=both["day"], y=both[f"{mcol}_last"], name=label(last_m), mode="lines+markers",
                            line=dict(dash="dot"), customdata=both["date_last"].dt.strftime("%d %b"),
                            hovertemplate="%{customdata}: %{y:" + hfmt + "}<extra>" + label(last_m) + "</extra>")
            fig.add_scatter(x=both["day"], y=both[f"{mcol}_this"], name=label(this_m), mode="lines+markers",
                            customdata=both["date_this"].dt.strftime("%d %b"),
                            hovertemplate="%{customdata}: %{y:" + hfmt + "}<extra>" + label(this_m) + "</extra>")
            fig.update_layout(**layout, height=340, xaxis_title="Day of month", yaxis_tickformat=tickfmt,
                              legend=dict(orientation="h", y=1.1))
            st.plotly_chart(fig, width="stretch", key="mom_lines")
        with g2:
            st.markdown(f"**Change on each day ({label(this_m)} minus {label(last_m)})**")
            ch = both.dropna(subset=["change"])
            good = ch["change"] <= 0 if mcol != "txn" else ch["change"] >= 0
            fig = go.Figure(go.Bar(x=ch["day"], y=ch["change"],
                                   marker_color=["#2e9e5b" if g else "#d64545" for g in good]))
            fig.update_layout(**layout, height=340, xaxis_title="Day of month", yaxis_tickformat=tickfmt,
                              showlegend=False)
            fig.update_yaxes(hoverformat=hfmt)
            st.plotly_chart(fig, width="stretch", key="mom_change")
            st.caption("Green is better and red is worse. For transactions, higher is shown as better; "
                       "for alerts, fraud and rates, lower is.")

        # Running total (counts only)
        if not is_rate:
            st.markdown(f"**Running total of {metric.lower()} through the month**")
            cum = both[["day"]].copy()
            cum[label(last_m)] = both[f"{mcol}_last"].cumsum()
            cum[label(this_m)] = both[f"{mcol}_this"].where(both["day"] <= days_cur).cumsum()
            fig = px.line(cum, x="day", y=[label(last_m), label(this_m)], markers=True)
            fig.update_layout(**layout, height=320, xaxis_title="Day of month", yaxis_title=None, yaxis_tickformat=",")
            st.plotly_chart(fig, width="stretch", key="mom_cum")

        # Date-wise table, all metrics
        st.markdown("**Date-wise comparison**")
        cols_all = ["txn", "alerts", "fraud", "alert_rate", "fpr"]
        tbl = prev[["day", "date", *cols_all]].merge(cur[["day", "date", *cols_all]], on="day", how="outer",
                                                     suffixes=("_last", "_this")).sort_values("day")
        for k in cols_all:
            tbl[f"{k}_chg"] = (tbl[f"{k}_this"] - tbl[f"{k}_last"]) if k in ("alert_rate", "fpr") else \
                ((tbl[f"{k}_this"] - tbl[f"{k}_last"]) / tbl[f"{k}_last"]).where(tbl[f"{k}_last"] != 0)
        tbl["date_last"] = tbl["date_last"].dt.date
        tbl["date_this"] = tbl["date_this"].dt.date
        show_cols = st.multiselect("Metrics in table", list(MOM_METRICS), default=list(MOM_METRICS), key="mom_tbl_metrics")
        order = ["day", "date_last", "date_this"]
        cfg = {"day": st.column_config.NumberColumn("Day", format="%d"),
               "date_last": st.column_config.DateColumn(label(last_m), format="DD MMM"),
               "date_this": st.column_config.DateColumn(label(this_m), format="DD MMM")}
        short_this, short_last = pd.Period(this_m).strftime("%b"), pd.Period(last_m).strftime("%b")
        for name in show_cols:
            k, rate = MOM_METRICS[name]
            order += [f"{k}_last", f"{k}_this", f"{k}_chg"]
            num = "percent" if rate else "localized"
            cfg[f"{k}_last"] = st.column_config.NumberColumn(f"{name} · {short_last}", format=num)
            cfg[f"{k}_this"] = st.column_config.NumberColumn(f"{name} · {short_this}", format=num)
            cfg[f"{k}_chg"] = (st.column_config.NumberColumn(f"{name} · change (pts)", format="%.3f",
                                                             help="Difference in the rate, as a fraction (0.010 = 1 point)")
                               if rate else st.column_config.NumberColumn(f"{name} · change", format="percent"))
        st.dataframe(tbl[order], hide_index=True, width="stretch", column_config=cfg, height=min(38 * (len(tbl) + 1), 800))
        st.download_button("Download comparison as CSV", tbl[order].to_csv(index=False).encode("utf-8"),
                           file_name=f"upi_alerts_{last_m}_vs_{this_m}.csv", mime="text/csv", key="mom_dl")
        if len(prev) > days_cur:
            st.caption(f"Days {days_cur + 1}–{int(prev['day'].max())} exist only in {label(last_m)}, "
                       f"so their {label(this_m)} columns are empty.")
