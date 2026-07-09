import streamlit as st
import pandas as pd
import numpy as np
import io
import datetime
import unicodedata
import re

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="データクレンジング処理太郎mini Web版",
    layout="centered"
)

# セッションステートの初期化（ルール保持用）
if "rules" not in st.session_state:
    st.session_state.rules = []

# 大タイトル
st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            データクレンジング処理太郎mini
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("全半角・スペース処理特化版。対象列ごとに文字・記号・空白の処理ルールを指定してクレンジングを実行します。")

# 選択肢の定義
blank_action_options = {"何もしない": "none", "前後のみ削除": "strip", "すべて削除": "all"}
jp_options = {"何もしない": "none", "全角（推奨）": "zenkaku", "カナだけ半角": "hankaku"}
en_options = {"何もしない": "none", "半角（推奨）": "hankaku", "全角": "zenkaku"}
space_options = {"何もしない": "none", "半角": "hankaku", "全角": "zenkaku"}

# テキスト変換関数
def convert_text(text, jp_mode, en_mode, sp_mode):
    if not isinstance(text, str): 
        return text
    res = text
    
    if jp_mode == "zenkaku":
        res = unicodedata.normalize('NFKC', res)
    elif jp_mode == "hankaku":
        zen_to_han_kana_multi = {
            'ガ': 'ｶﾞ', 'ギ': 'ｷﾞ', 'グ': 'ｸﾞ', 'ゲ': 'ｹﾞ', 'ゴ': 'ｺﾞ', 'ザ': 'ｻﾞ', 'ジ': 'ｼﾞ', 'ズ': 'ｽﾞ', 'ゼ': 'ｾﾞ', 'ゾ': 'ｿﾞ', 'ダ': 'ﾀﾞ', 'ヂ': 'ﾁﾞ', 'ヅ': 'ﾂﾞ', 'デ': 'ﾃﾞ', 'ド': 'ﾄﾞ', 'バ': 'ﾊﾞ', 'ビ': 'ﾋﾞ', 'ブ': 'ﾌﾞ', 'ベ': 'ﾍﾞ', 'ボ': 'ﾎﾞ', 'パ': 'ﾊﾟ', 'ピ': 'ﾋﾟ', 'プ': 'ﾌﾟ', 'ペ': 'ﾍﾟ', 'ポ': 'ﾎﾟ', 'ヴ': 'ｳﾞ'
        }
        def to_half_kana(m):
            s = m.group(0)
            for zen, han in zen_to_han_kana_multi.items(): s = s.replace(zen, han)
            return s.translate(str.maketrans('アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲンァィゥェォッャュョー', 'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲンァィゥェォッャュョー'))
        res = re.sub(r'[ァ-ヶー]+', to_half_kana, res)

    en_t_z = '０１２３４５６７８９ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ！＂＃＄％＆’（）＊＋，－．／：；＜＝＞？＠［＼］＾＿｀｛｜｝～'
    en_t_h = '0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~'
    if en_mode == "hankaku": res = res.translate(str.maketrans(en_t_z, en_t_h))
    elif en_mode == "zenkaku": res = res.translate(str.maketrans(en_t_h, en_t_z))
    
    if sp_mode == "hankaku": res = res.replace(' ', ' ')
    elif sp_mode == "zenkaku": res = res.replace(' ', ' ')
        
    return res

def col_to_num(col_str):
    num = 0
    for char in col_str.upper():
        if 'A' <= char <= 'Z': num = num * 26 + (ord(char) - ord('A') + 1)
    return num - 1

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 対象ファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "処理したいExcel（.xlsx, .xls）またはCSVファイルを選択してください",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=False
)

# --------------------------------------------------------------------
# ■ 2. 列ごとのクレンジング設定
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            2. 列ごとのクレンジング設定
        </h2>
    </div>
""", unsafe_allow_html=True)

with st.container():
    col_input = st.text_input("対象列 (例: A, C):", placeholder="A, B, D...")
    
    col1, col2 = st.columns(2)
    with col1:
        blank_val = st.selectbox("空白（スペース）削除:", list(blank_action_options.keys()), index=0)
        en_val = st.selectbox("英数記号:", list(en_options.keys()), index=1)
    with col2:
        jp_val = st.selectbox("文字(カナ含む日本語):", list(jp_options.keys()), index=1)
        space_val = st.selectbox("空白（スペース）:", list(space_options.keys()), index=0)

    if st.button("この設定を追加する"):
        cols_clean = col_input.replace(" ", "")
        if not cols_clean:
            st.warning("対象列を入力してください。")
        else:
            st.session_state.rules.append({
                "cols_str": cols_clean,
                "blank_label": blank_val, "blank_val": blank_action_options[blank_val],
                "jp_label": jp_val, "jp_val": jp_options[jp_val],
                "en_label": en_val, "en_val": en_options[en_val],
                "space_label": space_val, "space_val": space_options[space_val]
            })
            st.rerun()

st.markdown("<div style='margin-top: 15px; font-weight: bold;'>現在追加されている設定リスト</div>", unsafe_allow_html=True)
if not st.session_state.rules:
    st.info("現在設定されているルールはありません。")
else:
    for i, r in enumerate(st.session_state.rules):
        rule_text = f"列[{r['cols_str']}] ｜ 空白:{r['blank_label']} ｜ 文字:{r['jp_label']} ｜ 英数:{r['en_label']} ｜ 空白統一:{r['space_label']}"
        c1, c2 = st.columns([8, 2])
        c1.text(rule_text)
        if c2.button("削除", key=f"del_{i}"):
            st.session_state.rules.pop(i)
            st.rerun()

# --------------------------------------------------------------------
# ■ 3. そのその他の設定
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            3. その他の設定
        </h2>
    </div>
""", unsafe_allow_html=True)

convert_num_flag = st.checkbox("設定した列の「数字列の自動数値化」も行う（カンマ等除去）", value=True)

# --------------------------------------------------------------------
# ■ 4. 処理実行 & ダウンロード
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

if st.button("クレンジング実行・保存", type="primary", use_container_width=True):
    if uploaded_file is None:
        st.warning("ファイルがアップロードされていません。")
    elif not st.session_state.rules:
        st.warning("処理ルールが1つも設定されていません。")
    else:
        try:
            with st.spinner("データを読み込み中..."):
                ext = uploaded_file.name.split('.')[-1].lower()
                if ext == "csv":
                    try:
                        df_raw = pd.read_csv(uploaded_file, encoding='utf-8-sig')
                    except UnicodeDecodeError:
                        uploaded_file.seek(0)
                        df_raw = pd.read_csv(uploaded_file, encoding='shift_jis')
                else:
                    df_raw = pd.read_excel(uploaded_file)

            with st.spinner("クレンジング処理を実行中..."):
                df_cleaned = df_raw.copy()
                
                # 数値列へ文字列（全半角スペース等）を一時的に代入する際のエラーを防ぐため、全体をobject型に変換
                df_cleaned = df_cleaned.astype(object)
                
                stats = {1: 0, 2: 0}
                change_map = pd.DataFrame(0, index=df_raw.index, columns=df_raw.columns, dtype=int)

                t_set = {}
                for r in st.session_state.rules:
                    for c in r["cols_str"].split(","):
                        if c:
                            idx = col_to_num(c)
                            if idx < len(df_cleaned.columns):
                                t_set[df_cleaned.columns[idx]] = {"jp": r["jp_val"], "en": r["en_val"], "blank": r["blank_val"], "sp": r["space_val"]}
                
                for col, m in t_set.items():
                    for idx, v in df_cleaned[col].items():
                        if pd.notnull(v):
                            s_orig = str(v)
                            s = convert_text(s_orig, m["jp"], m["en"], m["sp"])
                            if s != s_orig:
                                stats[2] += 1
                                change_map.at[idx, col] |= 2 
                            
                            s_pre = s
                            b_m = m["blank"]
                            if b_m != "none":
                                s = re.sub(r'\s+', '', s) if b_m == "all" else s.strip()
                                if s != s_pre:
                                    stats[1] += 1
                                    change_map.at[idx, col] |= 1 
                            df_cleaned.at[idx, col] = s

                    if convert_num_flag:
                        conv = pd.to_numeric(df_cleaned[col].astype(str).str.replace(',', ''), errors='coerce')
                        if conv.notnull().sum() > len(df_cleaned) * 0.5:
                            mask = (df_cleaned[col].astype(str) != conv.astype(str)) & conv.notnull()
                            change_map.loc[mask, col] |= 2 
                            df_cleaned[col] = conv

            with st.spinner("出力用Excelファイルを作成中..."):
                excel_buffer = io.BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
                    df_cleaned.to_excel(writer, sheet_name='クレンジング後', index=False)
                    wb = writer.book
                    
                    f1 = wb.add_format({'bg_color': '#CCEEFF', 'border': 1})
                    f2 = wb.add_format({'bg_color': '#E2EFDA', 'border': 1})
                    f3 = wb.add_format({'bg_color': '#FFFF00', 'border': 1})
                    h_f = wb.add_format({'bold': 1, 'bg_color': '#D9E1F2', 'border': 1})
                    n_f = wb.add_format({'border': 1})
                    v_f = wb.add_format({'border': 1, 'text_wrap': True, 'valign': 'vcenter'})

                    ws_l = wb.add_worksheet('CleaningLog')
                    ws_l.set_column(0, 0, 40)
                    ws_l.set_column(1, 1, 60)
                    rules_str = "\n".join([f"列{r['cols_str']}: スペース処理[{r['blank_label']}], 文字[{r['jp_label']}], 英数[{r['en_label']}], 統一[{r['space_label']}]" for r in st.session_state.rules])
                    log_d = [("処理日時", datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')), ("設定ルール", rules_str), ("数値化", "ON" if convert_num_flag else "OFF"), ("①空白修正(水色)", stats[1]), ("②文字型修正(緑)", stats[2])]
                    for i, (k, v) in enumerate(log_d): 
                        ws_l.write(i, 0, k, v_f)
                        ws_l.write(i, 1, v, v_f)

                    ws_c = wb.add_worksheet('比較用_元データ')
                    legend_bold = wb.add_format({'bold': 1, 'valign': 'vcenter'})
                    ws_c.write(0, 0, "■ セルの色の意味：", legend_bold)
                    ws_c.write(0, 1, "水色：空白を処理", f1)
                    ws_c.write(0, 2, "緑色：文字型を処理", f2)
                    ws_c.write(0, 3, "黄色：両方を処理(重複)", f3)

                    for c, col_n in enumerate(df_raw.columns):
                        ws_c.write(2, c * 2, f"{col_n}(元データ)", h_f)
                        ws_c.write(2, c * 2 + 1, f"{col_n}(クレンジング後)", h_f)
                    
                    for r, (idx, row) in enumerate(df_raw.iterrows()):
                        for c, col_n in enumerate(df_raw.columns):
                            val = change_map.at[idx, col_n]
                            fmt = n_f
                            if val == 1: fmt = f1
                            elif val == 2: fmt = f2
                            elif val == 3: fmt = f3 
                            ws_c.write(r + 3, c * 2, row[col_n] if pd.notnull(row[col_n]) else "", fmt)
                            c_val = df_cleaned.at[idx, col_n]
                            ws_c.write(r + 3, c * 2 + 1, c_val if pd.notnull(c_val) else "", n_f)

                download_data = excel_buffer.getvalue()
                now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"cleansed_{now_str}.xlsx"

            st.success("処理が完了しました！以下のボタンからダウンロードしてください。")
            st.download_button(
                label="クレンジング済みデータをダウンロードする",
                data=download_data,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"処理中にエラーが発生しました。ファイル形式やデータ内容をご確認ください。\n詳細: {e}")