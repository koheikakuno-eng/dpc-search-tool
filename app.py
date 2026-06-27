from __future__ import annotations

import sqlite3
import re
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
import streamlit as st

DB_PATH = Path(__file__).with_name("dpc_search.sqlite")

KCODE_NOTE = "この件数はKコード単独ではなく、KコードまたはK名称を含むDPC手術分類グループ件数です。"


def connect() -> sqlite3.Connection:
    if not DB_PATH.exists():
        st.error(f"DBファイルが見つかりません: {DB_PATH}")
        st.stop()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def read_df(conn: sqlite3.Connection, sql: str, params: Tuple[Any, ...] = ()) -> pd.DataFrame:
    return pd.read_sql_query(sql, conn, params=params)


def has_column(conn: sqlite3.Connection, table: str, column: str) -> bool:
    rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
    return any(row[1] == column for row in rows)




def split_keywords(keyword: str) -> List[str]:
    """半角/全角スペース、カンマ区切りで複数キーワードに分割する。"""
    return [token.strip() for token in re.split(r"[\s　,、]+", keyword.strip()) if token.strip()]


def normalize_kcode_token(token: str) -> str:
    """Kコード検索用に全角K・長音などを簡易正規化する。"""
    return (
        token.upper()
        .replace("－", "-")
        .replace("ー", "-")
        .replace("−", "-")
        .replace("Ｋ", "K")
        .replace("ｋ", "K")
    )


def combine_keyword_clauses(clauses: List[str], logic: str) -> str:
    operator = " AND " if logic == "AND" else " OR "
    return "(" + operator.join(clauses) + ")"


def sidebar_options(conn: sqlite3.Connection) -> Dict[str, Any]:
    years = [row[0] for row in conn.execute("SELECT DISTINCT year FROM case_counts ORDER BY year DESC").fetchall()]
    mdcs = conn.execute(
        "SELECT DISTINCT mdc_code, mdc_name FROM case_counts ORDER BY mdc_code"
    ).fetchall()
    prefs = [
        row[0]
        for row in conn.execute(
            "SELECT DISTINCT prefecture FROM facilities WHERE prefecture IS NOT NULL AND prefecture <> '' ORDER BY prefecture"
        ).fetchall()
    ]

    st.sidebar.header("検索条件")
    year = st.sidebar.selectbox("年度", years, index=0)
    search_type = st.sidebar.radio(
        "検索種別",
        ["Kコード・K名称", "DPCコード", "疾患名", "施設名"],
        horizontal=False,
    )
    keyword = st.sidebar.text_input("キーワード", value="K688" if search_type == "Kコード・K名称" else "")
    keyword_logic = st.sidebar.radio("複数語句の条件", ["AND", "OR"], horizontal=True, index=0)
    st.sidebar.caption("スペース、全角スペース、カンマ区切りで複数語句を指定できます。")

    mdc_labels = ["全て"] + [f"{row['mdc_code']}：{row['mdc_name']}" for row in mdcs]
    default_mdc_index = 0 if len(mdc_labels) == 1 else min(1, len(mdc_labels) - 1)
    mdc_label = st.sidebar.selectbox("MDC", mdc_labels, index=default_mdc_index)
    mdc_code = None if mdc_label == "全て" else mdc_label.split("：", 1)[0]

    pref_labels = ["全て"] + prefs
    prefecture = st.sidebar.selectbox("都道府県", pref_labels)
    min_count = st.sidebar.number_input("最小件数", min_value=1, value=1, step=1)
    display_mode = st.sidebar.radio(
        "表示形式",
        ["詳細表示（DPC・疾患名・手術分類別）", "施設別合計（DPC・疾患名・手術分類を非表示）"],
        horizontal=False,
        index=0,
    )
    limit = st.sidebar.selectbox("表示件数", [50, 100, 200, 500, 1000], index=1)
    return {
        "year": int(year),
        "search_type": search_type,
        "keyword": keyword.strip(),
        "keyword_logic": keyword_logic,
        "mdc_code": mdc_code,
        "prefecture": None if prefecture == "全て" else prefecture,
        "min_count": int(min_count),
        "aggregate_by_facility": display_mode.startswith("施設別合計"),
        "limit": int(limit),
    }


def base_filters(opts: Dict[str, Any], alias: str = "cc") -> Tuple[str, List[Any]]:
    clauses = [f"{alias}.year = ?", f"{alias}.case_count >= ?"]
    params: List[Any] = [opts["year"], opts["min_count"]]
    if opts.get("mdc_code"):
        clauses.append(f"{alias}.mdc_code = ?")
        params.append(opts["mdc_code"])
    if opts.get("prefecture"):
        clauses.append("COALESCE(f.prefecture, cc.prefecture, '未設定') = ?")
        params.append(opts["prefecture"])
    return " AND ".join(clauses), params


def search_kcode(conn: sqlite3.Connection, opts: Dict[str, Any]) -> Tuple[pd.DataFrame, pd.DataFrame]:
    raw_keyword = opts["keyword"].strip()
    tokens = split_keywords(raw_keyword)
    if not tokens:
        return pd.DataFrame(), pd.DataFrame()

    keyword_clauses: List[str] = []
    keyword_params: List[Any] = []
    for token in tokens:
        code_token = normalize_kcode_token(token)
        keyword_clauses.append("(km.k_code LIKE ? OR km.k_name LIKE ?)")
        keyword_params.extend([f"%{code_token}%", f"%{token}%"])

    mapping_where = ["km.year = ?", combine_keyword_clauses(keyword_clauses, opts.get("keyword_logic", "AND"))]
    mapping_params: List[Any] = [opts["year"], *keyword_params]
    if opts.get("mdc_code"):
        mapping_where.append("km.mdc_code = ?")
        mapping_params.append(opts["mdc_code"])

    # 電子点数表上の対応先と、実際に（8）公開集計ファイル側に同じDPC×手術分類列があるかを併せて表示する。
    # 年度差や公開集計側の列欠落があると、電子点数表では候補があっても施設別症例数が0件に見えるため。
    mapping_sql = f"""
        SELECT
            km.mdc_code AS MDC,
            km.dpc_code AS DPC,
            km.disease_name AS 疾患名,
            km.mapped_branch_code AS 手術分類,
            km.surgery_flag AS 手術フラグ,
            km.k_code AS Kコード,
            km.k_name AS K名称,
            CASE WHEN COUNT(cc.id) > 0 THEN 'あり' ELSE 'なし' END AS 公開集計列,
            COUNT(DISTINCT cc.facility_code) AS 公開集計施設数,
            COALESCE(SUM(cc.case_count), 0) AS 公開集計件数合計
        FROM kcode_mapping km
        LEFT JOIN case_counts cc
          ON cc.year = km.year
         AND cc.mdc_code = km.mdc_code
         AND cc.dpc_code = km.dpc_code
         AND cc.branch_code = km.mapped_branch_code
        WHERE {' AND '.join(mapping_where)}
        GROUP BY
            km.mdc_code, km.dpc_code, km.disease_name, km.mapped_branch_code,
            km.surgery_flag, km.k_code, km.k_name
        ORDER BY km.mdc_code, km.dpc_code, km.mapped_branch_code, km.k_code
    """
    mapping_df = read_df(conn, mapping_sql, tuple(mapping_params))
    if mapping_df.empty:
        return mapping_df, pd.DataFrame()

    where, params = base_filters(opts, "cc")
    if opts.get("aggregate_by_facility"):
        sql = f"""
            WITH target_groups AS (
                SELECT
                    km.year,
                    km.mdc_code,
                    km.dpc_code,
                    km.mapped_branch_code,
                    GROUP_CONCAT(DISTINCT km.k_code || ' ' || COALESCE(km.k_name, '')) AS kcodes
                FROM kcode_mapping km
                WHERE {' AND '.join(mapping_where)}
                GROUP BY km.year, km.mdc_code, km.dpc_code, km.mapped_branch_code
            ),
            matched AS (
                SELECT
                    cc.id,
                    cc.facility_code,
                    cc.facility_name,
                    COALESCE(f.prefecture, cc.prefecture, '未設定') AS prefecture,
                    f.dpc_beds,
                    f.total_beds,
                    cc.case_count,
                    target_groups.kcodes
                FROM case_counts cc
                JOIN target_groups
                  ON cc.year = target_groups.year
                 AND cc.mdc_code = target_groups.mdc_code
                 AND cc.dpc_code = target_groups.dpc_code
                 AND cc.branch_code = target_groups.mapped_branch_code
                LEFT JOIN facilities f
                  ON f.year = cc.year
                 AND f.facility_code = cc.facility_code
                WHERE {where}
            )
            SELECT
                facility_name AS 施設名,
                prefecture AS 都道府県,
                dpc_beds AS DPC算定病床数,
                total_beds AS 病床総数,
                SUM(case_count) AS 件数,
                GROUP_CONCAT(DISTINCT kcodes) AS 該当Kコード
            FROM matched
            GROUP BY facility_code, facility_name, prefecture, dpc_beds, total_beds
            ORDER BY SUM(case_count) DESC, facility_name ASC
            LIMIT ?
        """
    else:
        sql = f"""
            WITH target_groups AS (
                SELECT
                    km.year,
                    km.mdc_code,
                    km.dpc_code,
                    km.mapped_branch_code,
                    GROUP_CONCAT(DISTINCT km.k_code || ' ' || COALESCE(km.k_name, '')) AS kcodes
                FROM kcode_mapping km
                WHERE {' AND '.join(mapping_where)}
                GROUP BY km.year, km.mdc_code, km.dpc_code, km.mapped_branch_code
            )
            SELECT
                cc.facility_name AS 施設名,
                COALESCE(f.prefecture, cc.prefecture, '未設定') AS 都道府県,
                f.dpc_beds AS DPC算定病床数,
                f.total_beds AS 病床総数,
                cc.dpc_code AS DPC,
                cc.disease_name AS 疾患名,
                cc.branch_code AS 手術分類,
                cc.case_count AS 件数,
                target_groups.kcodes AS 該当Kコード
            FROM case_counts cc
            JOIN target_groups
              ON cc.year = target_groups.year
             AND cc.mdc_code = target_groups.mdc_code
             AND cc.dpc_code = target_groups.dpc_code
             AND cc.branch_code = target_groups.mapped_branch_code
            LEFT JOIN facilities f
              ON f.year = cc.year
             AND f.facility_code = cc.facility_code
            WHERE {where}
            ORDER BY cc.case_count DESC, cc.facility_name ASC
            LIMIT ?
        """
    df = read_df(conn, sql, tuple(mapping_params + params + [opts["limit"]]))
    return mapping_df, df


def search_normal(conn: sqlite3.Connection, opts: Dict[str, Any]) -> pd.DataFrame:
    keyword = opts["keyword"]
    tokens = split_keywords(keyword)
    where, params = base_filters(opts, "cc")
    field = None
    if opts["search_type"] == "DPCコード":
        field = "cc.dpc_code"
    elif opts["search_type"] == "疾患名":
        field = "cc.disease_name"
    elif opts["search_type"] == "施設名":
        field = "cc.facility_name"

    if field and tokens:
        clauses = []
        for token in tokens:
            clauses.append(f"{field} LIKE ?")
            params.append(f"%{token}%")
        where += " AND " + combine_keyword_clauses(clauses, opts.get("keyword_logic", "AND"))

    if opts.get("aggregate_by_facility"):
        sql = f"""
            SELECT
                cc.facility_name AS 施設名,
                COALESCE(f.prefecture, cc.prefecture, '未設定') AS 都道府県,
                f.dpc_beds AS DPC算定病床数,
                f.total_beds AS 病床総数,
                SUM(cc.case_count) AS 件数
            FROM case_counts cc
            LEFT JOIN facilities f
              ON f.year = cc.year
             AND f.facility_code = cc.facility_code
            WHERE {where}
            GROUP BY cc.facility_code, cc.facility_name, COALESCE(f.prefecture, cc.prefecture, '未設定'), f.dpc_beds, f.total_beds
            ORDER BY SUM(cc.case_count) DESC, cc.facility_name ASC
            LIMIT ?
        """
    else:
        sql = f"""
            SELECT
                cc.facility_name AS 施設名,
                COALESCE(f.prefecture, cc.prefecture, '未設定') AS 都道府県,
                f.dpc_beds AS DPC算定病床数,
                f.total_beds AS 病床総数,
                cc.dpc_code AS DPC,
                cc.disease_name AS 疾患名,
                cc.branch_code AS 手術分類,
                cc.branch_name AS 分類名,
                cc.case_count AS 件数
            FROM case_counts cc
            LEFT JOIN facilities f
              ON f.year = cc.year
             AND f.facility_code = cc.facility_code
            WHERE {where}
            ORDER BY cc.case_count DESC, cc.facility_name ASC
            LIMIT ?
        """
    return read_df(conn, sql, tuple(params + [opts["limit"]]))


def render_summary(df: pd.DataFrame) -> None:
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("表示件数", f"{len(df):,}")
    c2.metric("件数合計", f"{int(df['件数'].sum()):,}" if not df.empty and "件数" in df else "0")
    c3.metric("施設数", f"{df['施設名'].nunique():,}" if not df.empty and "施設名" in df else "0")
    c4.metric("DPC数", f"{df['DPC'].nunique():,}" if not df.empty and "DPC" in df else "0")
    if not df.empty and "病床総数" in df:
        beds = pd.to_numeric(df["病床総数"], errors="coerce")
        c5.metric("最大病床総数", f"{int(beds.max()):,}" if beds.notna().any() else "-")
    else:
        c5.metric("最大病床総数", "-")


def render_metadata(conn: sqlite3.Connection) -> None:
    if not has_column(conn, "facilities", "total_beds"):
        return
    rows = conn.execute(
        """
        SELECT
            COUNT(*) AS facility_rows,
            SUM(CASE WHEN prefecture IS NOT NULL AND prefecture <> '' AND prefecture <> '未設定' THEN 1 ELSE 0 END) AS pref_rows,
            SUM(CASE WHEN total_beds IS NOT NULL THEN 1 ELSE 0 END) AS total_beds_rows,
            SUM(CASE WHEN dpc_beds IS NOT NULL THEN 1 ELSE 0 END) AS dpc_beds_rows
        FROM facilities
        """
    ).fetchone()
    st.caption(
        f"施設マスタ: {rows['facility_rows']:,}件 / 都道府県あり {rows['pref_rows']:,}件 / "
        f"病床総数あり {rows['total_beds_rows']:,}件 / DPC算定病床数あり {rows['dpc_beds_rows']:,}件"
    )


def main() -> None:
    st.set_page_config(page_title="DPC施設別症例数検索 v0.2.4 R6", layout="wide")
    st.title("DPC施設別症例数検索ツール v0.2.4（令和6年度MDC06版）")
    st.caption("令和6年度MDC06版。DB設計は全MDC対応です。施設概要表から都道府県・病床数も保持しています。")

    conn = connect()
    render_metadata(conn)
    opts = sidebar_options(conn)

    with st.expander("このツールの注意点", expanded=False):
        st.write(
            "- 初期版はアップロード済みのMDC06『疾患別手術別集計』を取り込んでいます。\n"
            "- 件数列のみを対象にしています。在院日数列は検索対象外です。\n"
            "- 施設概要表から、都道府県、DPC算定病床数、病床総数、病院類型などを施設マスタに保持しています。検索結果には主要項目のみ表示します。\n"
            "- キーワードはスペース、全角スペース、カンマ区切りで複数語句を指定できます。AND/ORはサイドバーで選択できます。\n"
            "- 表示形式で『施設別合計』を選ぶと、DPC・疾患名・手術分類を非表示にし、施設ごとの件数合計を表示します。\n"
            "- Kコード・K名称検索では、Kコード単独の算定回数ではなく、電子点数表で対応するDPC手術分類グループの施設別件数を表示します。"
        )

    if opts["search_type"] == "Kコード・K名称":
        st.warning(KCODE_NOTE)
        mapping_df, result_df = search_kcode(conn, opts)
        st.subheader("電子点数表上の対応先")
        if mapping_df.empty:
            st.info("該当するKコード・K名称対応が見つかりません。")
            return
        st.dataframe(mapping_df, use_container_width=True, hide_index=True)
        if "公開集計列" in mapping_df.columns:
            missing_df = mapping_df[mapping_df["公開集計列"] == "なし"]
            if not missing_df.empty:
                st.warning(
                    "電子点数表上の対応先はありますが、現在取り込んでいる（8）疾患別手術別集計ファイルには、"
                    "同じDPC×手術分類の施設別件数列がない対応があります。"
                    "データ年度の不一致、または公開集計側に列が出ていないことが考えられます。"
                )
                st.dataframe(missing_df, use_container_width=True, hide_index=True)
    else:
        result_df = search_normal(conn, opts)

    st.subheader("施設別症例数")
    if result_df.empty:
        st.info("該当する施設別症例数が見つかりません。検索条件を変更してください。")
        return

    render_summary(result_df)
    st.dataframe(result_df, use_container_width=True, hide_index=True)

    csv_data = result_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "CSVをダウンロード",
        data=csv_data,
        file_name="dpc_facility_case_search_results.csv",
        mime="text/csv",
    )


if __name__ == "__main__":
    main()
