import time
import streamlit as st
from docx_parser import parse_docx, check_numbering, create_annotated_docx
from checker import check_references_batch

MAX_REFERENCES = 100  # チェック可能な最大文献数
CHUNK_SIZE = 15       # 1回のAI送信あたりの分割件数
MAX_FILE_SIZE_MB = 1  # アップロード上限（MB）
MAX_RETRIES = 3       # 混雑エラー時の自動リトライ回数

st.set_page_config(page_title="引用文献チェッカー（医療安全管理学系）", layout="wide")

# --- 簡易パスワード認証（SecretsにAPP_PASSWORDが設定されている場合のみ有効） ---
app_password = st.secrets.get("APP_PASSWORD", "")
if app_password:
    if not st.session_state.get("authenticated", False):
        st.title("修士論文・研究計画書 引用文献チェッカー")
        pwd = st.text_input("学内共通パスワードを入力してください", type="password")
        if st.button("ログイン", type="primary"):
            if pwd == app_password:
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("パスワードが正しくありません。")
        st.stop()

st.title("修士論文・研究計画書 引用文献チェッカー")
st.caption(f"対象：医療安全管理学系 記載要領準拠（文献リスト専用・最大{MAX_REFERENCES}件・{MAX_FILE_SIZE_MB}MBまで）")
st.info(
    "【ご利用にあたっての注意】\n"
    "- 本アプリはあくまで滋慶医療科学大学大学院の修士論文文献リスト記載用のフォーマットに整えるためのものであり、他のフォーマットには適用できません。\n"
    "- 論文全体ではなく、「引用文献リスト」の部分だけを抜き出したWordファイル（.docx）をアップロードしてください（斜体などの書式を保つため、テキストではなくWord形式のまま保存してください）。\n"
    "- アップロードできるファイルサイズは最大1MBです。\n"
    "- 「1. 文献番号の連番チェック」は、ファイルをアップロードすると自動的に実行されます。\n"
    "- その後「フォーマットチェックを実行する」ボタンを押した際、無料枠のAIモデルを使用しているため、時間帯によってはサーバーの混雑によりエラーが発生し、エラーが長引くことがあります。エラー時は自動で再試行する仕様になっていますが、それでも途中で止まってしまう場合は、時間帯を変えて再度お試しください。\n"
    "- 無料の仕組みを利用しているため、アプリ全体で1日あたりの利用量に上限があります。修正をまとめて行ってから再チェックするなど、なるべく連続での実行は控えていただくようご協力ください。"
)

# サーバー側（Secrets）のAPIキーを取得
default_api_key = st.secrets.get("GEMINI_API_KEY", "")

# サイドバー設定
with st.sidebar:
    st.header("設定")
    if default_api_key:
        st.success("共通APIキーが設定されています")
        custom_key = st.text_input(
            "【任意】自分のAPIキーを使う場合",
            type="password",
            help="混雑等でエラーが出る場合のみ、ご自身のGemini APIキーを入力してください。",
        )
        api_key = custom_key.strip() if custom_key.strip() else default_api_key
    else:
        api_key = st.text_input("Gemini APIキー", type="password")

    model_name = st.text_input(
        "使用モデル",
        value="gemini-3.5-flash-lite",
        help="Google AI Studioで利用可能なモデル名を指定します。",
    )

uploaded_file = st.file_uploader(
    f"文献リストのWordファイル（.docx / 上限 {MAX_FILE_SIZE_MB}MB）をアップロードしてください",
    type=["docx"],
)

if uploaded_file is not None:
    if uploaded_file.size > MAX_FILE_SIZE_MB * 1024 * 1024:
        st.error(f"ファイルサイズが上限（{MAX_FILE_SIZE_MB}MB）を超えています。論文全体ではなく、文献リストの部分だけを別ファイルに保存してアップロードしてください。")
        st.stop()

    file_bytes = uploaded_file.read()
    parsed = parse_docx(file_bytes)
    all_refs = parsed["references"]

    if not all_refs:
        st.warning("番号付き（1) など）の文献項目が抽出できませんでした。番号の書式を確認してください。")
    else:
        st.success(f"文献リストを **{len(all_refs)}件** 抽出しました。")

        if len(all_refs) > MAX_REFERENCES:
            st.warning(
                f"抽出された文献が {len(all_refs)}件 あります。"
                f"フォーマットチェックは先頭 **{MAX_REFERENCES}件** までが対象となります。"
            )
            target_refs = all_refs[:MAX_REFERENCES]
        else:
            target_refs = all_refs

        # 1. 連番チェック
        st.subheader("1. 文献番号の連番チェック")
        numbering_warnings = check_numbering(all_refs)
        if not numbering_warnings:
            st.info("文献番号は1から正しく連番になっています。")
        else:
            for w in numbering_warnings:
                st.warning(w)

        # 2. AIによる記載要領チェック（最大100件対象）
        st.subheader(f"2. 記載要領フォーマットチェック（対象: {len(target_refs)}件）")
        if st.button("フォーマットチェックを実行する", type="primary", disabled=not api_key):
            all_results = []
            progress_bar = st.progress(0)
            status_text = st.empty()

            chunks = [target_refs[i:i + CHUNK_SIZE] for i in range(0, len(target_refs), CHUNK_SIZE)]
            for idx, chunk in enumerate(chunks):
                processed = min((idx + 1) * CHUNK_SIZE, len(target_refs))
                status_text.text(f"チェック中... ({processed} / {len(target_refs)} 件)")

                success = False
                last_err = None
                for attempt in range(1, MAX_RETRIES + 1):
                    try:
                        res = check_references_batch(api_key, chunk, model_name=model_name)
                        all_results.extend(res)
                        success = True
                        break
                    except Exception as e:
                        last_err = e
                        err_str = str(e)
                        if ("503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str) and attempt < MAX_RETRIES:
                            wait_sec = 5 * attempt
                            status_text.text(f"サーバー混雑のため {wait_sec}秒後に再試行します... ({attempt}/{MAX_RETRIES})")
                            time.sleep(wait_sec)
                        else:
                            break

                if not success:
                    st.error(f"バッチ {idx + 1} の処理中にエラーが発生しました: {last_err}")
                    break

                progress_bar.progress((idx + 1) / len(chunks))
                if idx + 1 < len(chunks):
                    time.sleep(1)  # 連続リクエストによる混雑回避

            status_text.text("チェック完了！")
            st.session_state["check_results"] = all_results
            st.session_state["parsed_refs"] = target_refs
            st.session_state["file_bytes"] = file_bytes
            st.session_state["file_name"] = uploaded_file.name

# 結果の表示
if "check_results" in st.session_state:
    results = st.session_state["check_results"]
    refs_map = {r["number"]: r for r in st.session_state["parsed_refs"]}
    results_map = {r["number"]: r for r in results}

    ng_count = sum(1 for r in results if r["status"] == "要修正")
    ok_count = len(results) - ng_count

    col1, col2, col3 = st.columns(3)
    col1.metric("チェック総数", f"{len(results)}件")
    col2.metric("OK", f"{ok_count}件")
    col3.metric("要修正", f"{ng_count}件")

    annotated_bytes = create_annotated_docx(
        st.session_state["file_bytes"],
        st.session_state["parsed_refs"],
        results_map,
    )
    st.download_button(
        label="指摘・修正案を追記した確認用Wordファイル（.docx）をダウンロード",
        data=annotated_bytes,
        file_name=f"checked_{st.session_state['file_name']}",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

    only_ng = st.checkbox("「要修正」の文献のみ表示する", value=True)
    for r in results:
        if only_ng and r["status"] == "OK":
            continue
        num = r["number"]
        orig = refs_map.get(num, {}).get("marked_text", "")
        badge = "🟢 OK" if r["status"] == "OK" else "🔴 要修正"

        with st.expander(f"{badge} | {num}) [{r['category']}] {orig[:60]}...", expanded=(r["status"] == "要修正")):
            st.markdown(f"**元の記載（`*`は斜体）：**\n> {orig}")
            if r["issues"]:
                st.markdown("**指摘事項：**")
                for issue in r["issues"]:
                    st.markdown(f"- {issue}")
                st.markdown(f"**修正案：**\n> {r['corrected_text']}")
