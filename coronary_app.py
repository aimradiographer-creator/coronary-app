import streamlit as st
import pandas as pd
import os
import json
import streamlit.components.v1 as components
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment

st.set_page_config(
    page_title="冠動脈解析所見入力",
    layout="centered"
)

DATABASE_FILE = "冠動脈解析所見.xlsx"

st.title("冠動脈解析所見入力")
st.caption("担当技師：増谷")


def format_excel(file_name):
    wb = load_workbook(file_name)
    ws = wb.active

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 90
    ws.column_dimensions["E"].width = 80

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="top"
            )

    wb.save(file_name)


def load_history():
    if os.path.exists(DATABASE_FILE):
        return pd.read_excel(DATABASE_FILE)
    return pd.DataFrame()


def save_history(df):
    df.to_excel(DATABASE_FILE, index=False)
    format_excel(DATABASE_FILE)


if st.button("🔄 入力だけリセット"):
    st.session_state.clear()
    st.rerun()


st.markdown("## 基本情報")

calcium_score = st.text_input(
    "石灰化スコア",
    key="calcium_score"
)

st.markdown("## 冠動脈所見")

coronary_numbers = [
    "#1",
    "#2",
    "#3",
    "#4",
    "#5",
    "#6",
    "#7",
    "#8",
    "#9",
    "#10",
    "#11",
    "#12",
    "#13",
    "#14",
    "#15",
    "HL"
]

stenosis_options = [
    "なし",
    "25%",
    "50%",
    "75%",
    "90%",
    "95%",
    "99%"
]

plaque_options = [
    "なし",
    "石灰化プラーク",
    "非石灰化プラーク",
    "混合プラーク"
]

findings = []

for number in coronary_numbers:
    with st.expander(number):
        stenosis = st.radio(
            "狭窄率",
            stenosis_options,
            horizontal=True,
            key=f"{number}_stenosis"
        )

        plaque = st.radio(
            "プラーク性状",
            plaque_options,
            horizontal=True,
            key=f"{number}_plaque"
        )

        memo = st.text_input(
            "コメント",
            key=f"{number}_memo"
        )

        if stenosis != "なし" or plaque != "なし" or memo:
            parts = []

            if stenosis != "なし":
                parts.append(f"{stenosis}狭窄")

            if plaque != "なし":
                parts.append(plaque)

            if memo:
                parts.append(memo)

            findings.append({
                "冠動脈番号": number,
                "狭窄率": stenosis,
                "プラーク性状": plaque,
                "コメント": memo,
                "所見": f"{number}: " + " ".join(parts)
            })


report_lines = [
    "冠動脈解析（担当技師：増谷）",
    f"石灰化スコア：{calcium_score}",
    ""
]

if findings:
    for item in findings:
        report_lines.append(item["所見"])
else:
    report_lines.append("有意狭窄を認めません。")

final_report = "\n".join(report_lines)

st.markdown("## 自動作成所見")

st.text_area(
    "コピー用所見",
    final_report,
    height=300
)

safe_report = final_report.replace("`", "'").replace("\\", "\\\\")

components.html(
    f"""
    <button
    onclick="navigator.clipboard.writeText(`{safe_report}`)"
    style="
        width:100%;
        height:50px;
        font-size:18px;
        background-color:#4CAF50;
        color:white;
        border:none;
        border-radius:8px;">
        📋 所見をコピー
    </button>
    """,
    height=60
)


st.markdown("## 💾 症例保存")

if st.button("この症例を保存"):
    history_df = load_history()

    if history_df.empty:
        case_number = 1
    else:
        case_number = len(history_df) + 1

    save_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    input_data = {
        "石灰化スコア": calcium_score,
        "所見詳細": findings
    }

    new_row = pd.DataFrame([{
        "症例番号": f"症例{case_number:03d}",
        "保存日時": save_time,
        "石灰化スコア": calcium_score,
        "所見": final_report,
        "入力データ": json.dumps(input_data, ensure_ascii=False)
    }])

    save_df = pd.concat(
        [history_df, new_row],
        ignore_index=True
    )

    save_history(save_df)

    st.success(f"症例{case_number:03d}を保存しました")
    st.rerun()


history_df = load_history()

if not history_df.empty:
    st.markdown("## 保存済み症例")

    st.dataframe(
        history_df[["症例番号", "保存日時", "石灰化スコア", "所見"]],
        use_container_width=True
    )

    st.markdown("### 症例呼び出し")

    selected_case = st.selectbox(
        "呼び出す症例",
        history_df["症例番号"].tolist()
    )

    selected_row = history_df[
        history_df["症例番号"] == selected_case
    ].iloc[0]

    st.text_area(
        "呼び出した所見",
        selected_row["所見"],
        height=250
    )

    safe_selected_report = str(selected_row["所見"]).replace("`", "'").replace("\\", "\\\\")

    components.html(
        f"""
        <button
        onclick="navigator.clipboard.writeText(`{safe_selected_report}`)"
        style="
            width:100%;
            height:50px;
            font-size:18px;
            background-color:#2196F3;
            color:white;
            border:none;
            border-radius:8px;">
            📋 呼び出した所見をコピー
        </button>
        """,
        height=60
    )

    st.markdown("### 症例削除")

    delete_case = st.selectbox(
        "削除する症例",
        history_df["症例番号"].tolist(),
        key="delete_case"
    )

    if st.button("🗑️ 選択症例を削除"):
        history_df = history_df[
            history_df["症例番号"] != delete_case
        ]

        if history_df.empty:
            os.remove(DATABASE_FILE)
        else:
            save_history(history_df)

        st.success(f"{delete_case}を削除しました")
        st.rerun()

    if st.button("🗑️ 全症例を削除"):
        if os.path.exists(DATABASE_FILE):
            os.remove(DATABASE_FILE)

        st.success("全症例を削除しました")
        st.rerun()

    with open(DATABASE_FILE, "rb") as f:
        st.download_button(
            label="保存済み症例Excelをダウンロード",
            data=f,
            file_name=DATABASE_FILE,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


if findings:
    st.markdown("## 今回入力一覧")

    current_df = pd.DataFrame(findings)

    st.dataframe(
        current_df,
        use_container_width=True
    )