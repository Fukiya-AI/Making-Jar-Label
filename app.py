"""ジャーラベル整理ツール（Streamlitアプリ）。

このアプリはローカル環境でのみ実行してください（外部への公開は行わないこと）。
実行: streamlit run app.py
"""

from pathlib import Path

import pandas as pd
import streamlit as st

from core.label_packer import LABELS_PER_PAGE, build_workbook

st.set_page_config(page_title="ジャーラベル整理", layout="wide")

st.title("ジャーラベル整理ツール")
st.warning(
    "このアプリは園児・園名などの情報を扱うため、ローカル環境でのみ実行してください。"
    "外部への公開は行わないでください。"
)
st.caption(
    "元のラベルExcel（1シート＝1得意先、印刷範囲に24枠のラベルグリッド）をアップロードすると、"
    "実際に使われているラベルだけをシート順のまま詰め直し、印刷用シートを追加します。"
    "得意先（シート）が変わるところは1行空けます。"
)

uploaded = st.file_uploader("元のラベルExcelをアップロードしてください", type=["xlsx"])

if uploaded:
    workbook_bytes, packed = build_workbook(uploaded)

    if not packed:
        st.error("ラベルが見つかりませんでした。ファイルの形式を確認してください。")
    else:
        page_count = packed[-1]["page"]
        st.success(f"{len(packed)}件のラベルを、{page_count}ページの印刷用シートに詰め直しました。")

        df = pd.DataFrame(packed)[["page", "row", "col", "source_sheet", "name", "class_name", "qty", "unit", "meal"]]
        df.columns = ["ページ", "行", "列", "元シート", "幼稚園名", "クラス名", "重量", "単位", "ご飯の種類"]
        st.dataframe(df, use_container_width=True)

        original_name = Path(uploaded.name).stem
        st.download_button(
            "変換後のExcelをダウンロード",
            data=workbook_bytes,
            file_name=f"{original_name}_印刷用.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
else:
    st.info("ファイルをアップロードすると、詰め直した結果がここに表示されます。")

st.caption(f"※ 1ページあたり{LABELS_PER_PAGE}枠（3列×8行）です。")
