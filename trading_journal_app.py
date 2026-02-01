"""
Streamlit DeFi-Journal mit Fokus auf Supplying/Borrowing.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import List

import pandas as pd
import streamlit as st

DATA_PATH = Path("defi_trades.xlsx")
COLUMNS: List[str] = ["Datum", "Coin", "Long/Short", "Protokoll", "Supplying", "Borrowing", "Notizen"]


def _ensure_schema(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    for col in COLUMNS:
        if col not in cleaned.columns:
            cleaned[col] = "" if col in ["Coin", "Long/Short", "Protokoll", "Notizen"] else 0.0
    cleaned = cleaned[COLUMNS]
    cleaned["Datum"] = pd.to_datetime(cleaned["Datum"], errors="coerce")
    cleaned["Supplying"] = pd.to_numeric(cleaned["Supplying"], errors="coerce").fillna(0.0)
    cleaned["Borrowing"] = pd.to_numeric(cleaned["Borrowing"], errors="coerce").fillna(0.0)
    cleaned["Long/Short"] = cleaned["Long/Short"].replace("", "Long")
    return cleaned


def load_trades() -> pd.DataFrame:
    if DATA_PATH.exists():
        df = pd.read_excel(DATA_PATH)
    else:
        df = pd.DataFrame(columns=COLUMNS)
    return _ensure_schema(df)


def save_trades(df: pd.DataFrame) -> None:
    df = _ensure_schema(df)
    df.to_excel(DATA_PATH, index=False)


def _render_style() -> None:
    st.markdown(
        """
        <style>
            .ratio-card {
                background: linear-gradient(135deg, #0e1a24, #132738);
                border: 1px solid rgba(26, 164, 211, 0.25);
                border-radius: 14px;
                padding: 1rem 1.25rem;
                color: #eaf6ff;
            }
            .chip-row {
                display: flex;
                gap: 0.5rem;
                flex-wrap: wrap;
                margin-bottom: 0.75rem;
            }
            .chip {
                background: rgba(26, 164, 211, 0.1);
                color: #d8f5ff;
                border: 1px solid rgba(26, 164, 211, 0.35);
                border-radius: 999px;
                padding: 0.35rem 0.85rem;
                font-size: 0.9rem;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_manage(df: pd.DataFrame) -> None:
    _render_style()
    st.subheader("Manage")

    if df.empty:
        st.info("Noch keine Eintraege vorhanden. Bitte unter „Trades erfassen“ hinzufügen.")
        return

    unique_coins = ["Alle"] + sorted(df["Coin"].dropna().unique().tolist())
    unique_protocols = ["Alle"] + sorted(df["Protokoll"].dropna().unique().tolist())

    filt_col1, filt_col2 = st.columns(2)
    with filt_col1:
        coin_filter = st.selectbox("Coin/Pair", unique_coins, index=0)
    with filt_col2:
        protocol_filter = st.selectbox("Protokoll", unique_protocols, index=0)

    filtered = df.copy()
    if coin_filter != "Alle":
        filtered = filtered[filtered["Coin"] == coin_filter]
    if protocol_filter != "Alle":
        filtered = filtered[filtered["Protokoll"] == protocol_filter]

    supplying_total = float(filtered["Supplying"].sum())
    borrowing_total = float(filtered["Borrowing"].sum())
    ratio = (supplying_total / borrowing_total * 100.0) if borrowing_total else 0.0
    ratio_bar = min(ratio / 300, 1.0)

    st.markdown('<div class="ratio-card">', unsafe_allow_html=True)
    st.markdown("###### Ratio")
    st.markdown(f"<span style='font-size:2.4rem;font-weight:600;'>{ratio:,.2f}%</span>", unsafe_allow_html=True)
    st.progress(ratio_bar)
    st.caption("Collateral / Safety (Ratio > 150% empfohlen)")
    st.markdown("</div>", unsafe_allow_html=True)

    s_col, b_col = st.columns(2)
    s_col.metric("Supplying", f"${supplying_total:,.0f}")
    b_col.metric("Borrowing", f"${borrowing_total:,.0f}")

    st.markdown("###### Positionen")
    st.dataframe(filtered[COLUMNS], use_container_width=True, hide_index=True)


def render_input(df: pd.DataFrame) -> pd.DataFrame:
    st.subheader("Trades erfassen")

    c1, c2, c3 = st.columns(3)
    trade_date = c1.date_input("Datum", value=date.today())
    coin = c2.text_input("Coin/Pair", value="WBTC/USDC")
    side = c3.selectbox("Long/Short", ["Long", "Short", "LP"])

    c4, c5 = st.columns(2)
    protocol = c4.text_input("Protokoll", value="Fluid")
    notes = c5.text_input("Notizen", value="")

    c6, c7 = st.columns(2)
    supplying = c6.number_input("Supplying ($)", min_value=0.0, value=0.0, step=100.0, format="%.2f")
    borrowing = c7.number_input("Borrowing ($)", min_value=0.0, value=0.0, step=100.0, format="%.2f")

    if st.button("Schnell hinzufügen"):
        new_row = {
            "Datum": pd.to_datetime(trade_date),
            "Coin": coin,
            "Long/Short": side,
            "Protokoll": protocol,
            "Supplying": supplying,
            "Borrowing": borrowing,
            "Notizen": notes,
        }
        df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        save_trades(df)
        st.success("Eintrag gespeichert.")

    st.divider()
    st.caption("Tabellenbearbeitung (Zeilen hinzufügen/löschen/ändern):")
    edited = st.data_editor(
        df,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "Datum": st.column_config.DateColumn("Datum", format="DD.MM.YYYY"),
            "Long/Short": st.column_config.SelectboxColumn("Long/Short", options=["Long", "Short", "LP"]),
        },
    )

    if st.button("Alle Änderungen speichern"):
        save_trades(edited)
        st.success("Änderungen übernommen.")
        df = edited

    return _ensure_schema(df)


def render_stats(df: pd.DataFrame) -> None:
    st.subheader("Auswertung")
    if df.empty:
        st.info("Keine Daten vorhanden.")
        return

    st.markdown("###### Kennzahlen")
    total_supply = float(df["Supplying"].sum())
    total_borrow = float(df["Borrowing"].sum())
    avg_ratio = (total_supply / total_borrow * 100.0) if total_borrow else 0.0

    m1, m2, m3 = st.columns(3)
    m1.metric("Supplying gesamt", f"${total_supply:,.0f}")
    m2.metric("Borrowing gesamt", f"${total_borrow:,.0f}")
    m3.metric("Durchschnittliche Ratio", f"{avg_ratio:,.2f}%")

    st.markdown("###### Supplying je Coin")
    st.bar_chart(df.groupby("Coin")["Supplying"].sum())

    st.markdown("###### Borrowing je Protokoll")
    st.bar_chart(df.groupby("Protokoll")["Borrowing"].sum())


def main() -> None:
    st.set_page_config(page_title="DeFi Journal", layout="wide")
    df = load_trades()

    tabs = st.tabs(["Manage", "Trades erfassen", "Auswertung"])
    with tabs[0]:
        render_manage(df)
    with tabs[1]:
        df = render_input(df)
    with tabs[2]:
        render_stats(df)


if __name__ == "__main__":
    main()
