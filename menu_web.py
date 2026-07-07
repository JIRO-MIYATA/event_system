import os
import sys
import subprocess
import socket
import time
import webbrowser
import pandas as pd
import streamlit as st
import json
import html
import psutil
import event_config

# Streamlitの画面設定
st.set_page_config(
    page_title="イベント管理システム 統合ポータル",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# =========================================================
# 差し込み印刷プレビュー表示モード (クエリパラメータ判定)
# =========================================================

# 定数定義
PORT_PORTAL = 8501
PORT_APP = 8502

# ポート使用状況チェック
def is_port_in_use(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(('127.0.0.1', port)) == 0

# 過去に起動した受付システムプロセスの強制終了処理 (二重起動・ゾンビ化防止)
def kill_existing_reception_processes():
    for proc in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            # nameがpython系で、cmdlineに 2_reception_system.py を含むものを終了
            if proc.info['name'] and 'python' in proc.info['name'].lower():
                cmdline = proc.info.get('cmdline') or []
                if any('2_reception_system.py' in cmd for cmd in cmdline):
                    proc.terminate()
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            pass
    time.sleep(0.5) # 終了反映待ち

# メールテンプレート管理用のヘルパー関数
def load_templates():
    template_file = "mail_templates.json"
    if os.path.exists(template_file):
        try:
            with open(template_file, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return event_config.DEFAULT_MAIL_TEMPLATES

def save_templates(templates):
    template_file = "mail_templates.json"
    try:
        with open(template_file, "w", encoding="utf-8") as f:
            json.dump(templates, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        st.error(f"テンプレートの保存に失敗しました: {e}")
        return False

def render_email_preview(subject, body, event_key):
    import qrcode
    import io
    import base64
    try:
        qr = qrcode.QRCode(version=1, box_size=3, border=1)
        qr.add_data("PREVIEW_ID")
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        buffered = io.BytesIO()
        img.save(buffered, format="PNG")
        qr_base64 = base64.b64encode(buffered.getvalue()).decode()
        dummy_qr_src = f"data:image/png;base64,{qr_base64}"
    except Exception:
        dummy_qr_src = ""

    dummy_seat = "OUT 8:30 スタート" if event_key == "golf" else "A-12"
    
    try:
        formatted_subject = subject.format(name="山田 太郎", seat=dummy_seat, c_id="TKT9999")
    except Exception:
        formatted_subject = subject

    try:
        formatted_body = body.format(name="山田 太郎", seat=dummy_seat, c_id="TKT9999")
    except Exception as e:
        formatted_body = f"プレースホルダーの書式にエラーがあります: {e}\n本文のタグ（{{name}}, {{seat}} 等）を確認してください。"

    escaped_body = html.escape(formatted_body)

    # プレビュー用ダミー画像タグ
    img_tag_preview = f'<img src="{dummy_qr_src}" style="width: 150px; height: 150px; vertical-align: middle; border: 1px solid #cbd5e1; border-radius: 4px;" />'
    
    dummy_qr_filename = "TKT9999_山田 太郎.png"
    target_text_zen = f"（{dummy_qr_filename}）"
    target_text_han = f"({dummy_qr_filename})"
    
    show_fallback_qr = False
    if target_text_zen in escaped_body:
        escaped_body = escaped_body.replace(target_text_zen, img_tag_preview)
    elif target_text_han in escaped_body:
        escaped_body = escaped_body.replace(target_text_han, img_tag_preview)
    else:
        show_fallback_qr = True

    preview_html = f"""
    <div style="border: 1px solid #cbd5e1; border-radius: 12px; padding: 1.5rem; background-color: white; font-family: 'Noto Sans JP', sans-serif; box-shadow: 0 4px 15px rgba(0, 0, 0, 0.05); margin-top: 1rem;">
        <div style="border-bottom: 2px solid #f1f5f9; padding-bottom: 0.75rem; margin-bottom: 1rem;">
            <div style="color: #64748b; font-size: 0.8rem; font-weight: bold; margin-bottom: 0.25rem;">【件名プレビュー】</div>
            <div style="font-weight: 700; color: #0f172a; font-size: 1.1rem;">{html.escape(formatted_subject)}</div>
        </div>
        <div>
            <div style="color: #64748b; font-size: 0.8rem; font-weight: bold; margin-bottom: 0.75rem;">【実際のメール本文プレビュー (受信時のイメージ)】</div>
            <div style="color: #334155; font-size: 0.95rem; line-height: 1.6; padding: 1.5rem; background-color: #ffffff; border-radius: 8px; border: 1px solid #cbd5e1; font-family: sans-serif; overflow-y: auto; max-height: 400px; box-shadow: inset 0 2px 4px rgba(0,0,0,0.02);">
                <div style="white-space: pre-wrap; word-break: break-all;">{escaped_body}</div>
                {"<br><div style='border-top: 1px solid #f1f5f9; padding-top: 1rem; margin-top: 1rem;'><img src='" + dummy_qr_src + "' style='width: 150px; height: 150px; border: 1px solid #cbd5e1; border-radius: 4px;' /><div style='font-size: 0.75rem; color: #64748b; margin-top: 4px; font-weight: bold;'>⚠️ 本文中に「（" + dummy_qr_filename + "）」の記述がないため、最下部にQRコードが自動追加されます。</div></div>" if show_fallback_qr else ""}
            </div>
        </div>
        <div style="border-top: 1px dashed #cbd5e1; margin-top: 1rem; padding-top: 1rem;">
            <div style="color: #64748b; font-size: 0.85rem; font-weight: bold; margin-bottom: 0.5rem;">📎 添付ファイル (1個)</div>
            <div style="display: flex; align-items: center; gap: 0.75rem; background-color: #f8fafc; padding: 0.5rem 1rem; border-radius: 8px; border: 1px solid #e2e8f0; width: fit-content;">
                <img src="{dummy_qr_src}" style="width: 40px; height: 40px; border-radius: 4px; border: 1px solid #cbd5e1;" />
                <div>
                    <div style="font-size: 0.85rem; font-weight: bold; color: #1e293b;">TKT9999_山田 太郎.png</div>
                    <div style="font-size: 0.75rem; color: #64748b;">受付用QRコード画像</div>
                </div>
            </div>
        </div>
    </div>
    """
    return preview_html

def render_template_editor_ui(event_key, event_name_jp):
    st.markdown(f"##### 📧 {event_name_jp} 案内メール文面設定")
    
    templates = load_templates()
    event_template = templates.get(event_key, {
        "subject": "【ご案内】当日の受付用QRコードについて",
        "body": ""
    })
    
    new_subject = st.text_input(
        "メール件名:", 
        value=event_template["subject"], 
        key=f"subject_{event_key}",
        placeholder="メールの件名を入力してください"
    )
    
    st.markdown("""
    <div style="background-color: #f0f9ff; border-left: 4px solid #0284c7; padding: 0.75rem; border-radius: 8px; font-size: 0.85rem; margin-bottom: 0.75rem; color: #0369a1;">
        <strong>💡 使用できる差込タグ (自動置換されます):</strong><br>
        • <code>{name}</code> : 参加者の氏名 (例: 山田 太郎)<br>
        • <code>{seat}</code> : 座席名またはゴルフのコース名 (例: A-12) ※本文からは削除されましたが必要に応じて使用可能です<br>
        • <code>{c_id}</code> : 参加者ID (例: TKT9999)
    </div>
    """, unsafe_allow_html=True)
    
    new_body = st.text_area(
        "メール本文 (テキスト形式):", 
        value=event_template["body"], 
        height=280, 
        key=f"body_{event_key}",
        placeholder="メールの本文を入力してください"
    )
    
    if st.button("💾 この設定を保存する", key=f"btn_save_{event_key}", type="primary", use_container_width=True):
        templates[event_key] = {
            "subject": new_subject,
            "body": new_body
        }
        if save_templates(templates):
            st.success(f"✨ {event_name_jp} のメール文面設定を保存しました！")
            time.sleep(1)
            st.rerun()
            
    st.markdown("##### 🔍 リアルタイムプレビュー")
    preview_html = render_email_preview(new_subject, new_body, event_key)
    st.markdown(preview_html, unsafe_allow_html=True)

# カスタムCSSでプレミアムなデザインを適用 (Streamlitコンテナの枠線をデコレート)
st.markdown("""
<style>
    /* 全体のフォントと背景 */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;800&family=Noto+Sans+JP:wght@300;400;700;900&display=swap');
    
    html, body, [data-testid="stAppViewContainer"] {
        font-family: 'Inter', 'Noto Sans JP', sans-serif;
        background-color: #f8fafc;
    }
    
    /* ヘッダーデザイン */
    .header-container {
        text-align: center;
        padding: 2.5rem 1rem 2rem 1rem;
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        border-radius: 16px;
        margin-bottom: 2rem;
        box-shadow: 0 10px 25px rgba(15, 23, 42, 0.15);
        color: white;
    }
    .header-title {
        font-size: 2.75rem;
        font-weight: 900;
        margin: 0;
        letter-spacing: -1px;
        background: linear-gradient(to right, #38bdf8, #818cf8);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .header-subtitle {
        font-size: 1.1rem;
        font-weight: 300;
        margin-top: 0.75rem;
        color: #94a3b8;
    }
    
    /* Streamlitコンテナ (border=True) を美しくデコレート */
    div[data-testid="stVerticalBlockBorderDiv"] {
        border: 1px solid #e2e8f0 !important;
        border-radius: 16px !important;
        box-shadow: 0 4px 15px rgba(0, 0, 0, 0.02) !important;
        background-color: white !important;
        padding: 1.75rem !important;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1) !important;
    }
    div[data-testid="stVerticalBlockBorderDiv"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 10px 20px rgba(0, 0, 0, 0.05) !important;
        border-color: #cbd5e1 !important;
    }
    
    /* セクション用タイトルのスタイル */
    .section-title {
        font-size: 1.5rem;
        font-weight: 800;
        color: #0f172a;
        margin-bottom: 0.5rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }
    .section-desc {
        font-size: 0.95rem;
        color: #475569;
        line-height: 1.6;
        margin-bottom: 1.5rem;
    }
    
    /* ステータスバッジ */
    .status-container {
        display: flex;
        align-items: center;
        gap: 0.5rem;
        margin-bottom: 1.5rem;
        font-size: 0.9rem;
        color: #475569;
    }
    .status-badge {
        display: inline-block;
        padding: 0.3rem 0.8rem;
        border-radius: 9999px;
        font-size: 0.8rem;
        font-weight: 700;
    }
    .status-active {
        background-color: #dcfce7;
        color: #15803d;
    }
    .status-inactive {
        background-color: #f1f5f9;
        color: #64748b;
    }
</style>
""", unsafe_allow_html=True)

# エラー表示用ダイアログ関数の定義
@st.dialog("⚠️ メール下書き作成エラー")
def show_validation_errors_dialog(error_messages):
    st.write("以下の理由により、メール下書きの作成を開始できませんでした。データを修正してから再度お試しください。")
    for msg in error_messages:
        st.markdown(f"- {msg}")
    if st.button("閉じる", use_container_width=True):
        st.session_state.validation_errors = None
        st.rerun()

# 事前チェック関数の定義
def validate_email_target(excel_file, event_key):
    if not os.path.exists(excel_file):
        return ["Excelファイルが見つかりません。名刺管理画面でデータを登録してください。"]
        
    try:
        df = event_config.safe_read_excel(excel_file)
    except Exception as e:
        return [f"Excelファイルの読み込みに失敗しました: {e}"]

    if df.empty:
        return ["Excelファイルにデータが登録されていません。"]

    cols = event_config.resolve_column_names(df, event_key)
    id_col = cols["id_col"]
    name_col = cols["name_col"]
    email_col = cols["email_col"]
    seat_col = cols["seat_col"]
    status_col = cols["status_col"]

    errors = []

    # ステータスごとの抽出
    status_series = df[status_col].fillna("").astype(str).str.strip()
    confirmed_df = df[status_series == "確定"]
    unconfirmed_df = df[~status_series.isin(["確定", "送信済み", "出席済"])]

    if confirmed_df.empty:
        if not unconfirmed_df.empty:
            errors.append("ステータスが「確定」になっていない未確定データがあります。管理画面でデータを確認し、ステータスを「確定」に変更してください。")
        else:
            errors.append("メール下書き作成の対象となるデータ（ステータスが「確定」のデータ）がありません。（すべてのデータが処理済みか、データが存在しません）")
        return errors

    # 詳細チェック
    for idx, row in confirmed_df.iterrows():
        name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        email = str(row[email_col]).strip() if pd.notna(row[email_col]) else ""
        c_id = str(row[id_col]).strip() if pd.notna(row[id_col]) else ""
        seat = str(row[seat_col]).strip() if pd.notna(row[seat_col]) else ""
        
        display_name = name if name and name != "nan" else f"行 {idx+2} (氏名不明)"

        if not c_id or c_id == "nan":
            errors.append(f"**{display_name}**: IDが未設定です。")
        if not name or name == "nan":
            errors.append(f"**行 {idx+2}**: 氏名が設定されていません。")
        if not email or email == "nan":
            errors.append(f"**{display_name}**: メールアドレスが設定されていません。")
        
        if event_key == "golf":
            if not seat or seat == "nan":
                errors.append(f"**{display_name}**: コース（座席）が設定されていません。管理画面からコースを登録してください。")

    return errors

# セッション状態の初期化
if 'running_process' not in st.session_state:
    st.session_state.running_process = None
if 'active_action' not in st.session_state:
    st.session_state.active_action = None
if 'validation_errors' not in st.session_state:
    st.session_state.validation_errors = None

# バリデーションエラーダイアログの監視と表示
if st.session_state.validation_errors:
    show_validation_errors_dialog(st.session_state.validation_errors)

# ヘッダー描画
st.markdown("""
<div class="header-container">
    <div class="header-title">Event System Portal</div>
    <div class="header-subtitle">AI-OCR 名刺管理 ＆ 受付システム 統合ポータル</div>
</div>
""", unsafe_allow_html=True)

# メイン名刺管理システムの稼働状況確認
app_running = is_port_in_use(PORT_APP)

# 当日受付システム（カメラ）を黒画面非表示で起動する関数
def run_reception_camera(event_label, event_arg):
    # 既存の受付プロセスを強制終了してから起動（多重起動による「Camera offline」ダミー窓の同時表示を防止）
    kill_existing_reception_processes()
    
    # Windowsでコマンドプロンプト画面を非表示（SW_HIDE = 0）にして起動する
    # これにより、黒い画面を出さずにカメラウィンドウ（OpenCV）だけをポップアップさせる
    cmd = [sys.executable, "2_reception_system.py", "--event", event_arg]
    try:
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startupinfo.wShowWindow = 0 # SW_HIDE (表示しない)
        
        subprocess.Popen(cmd, startupinfo=startupinfo)
        st.success(f"✨ {event_label} の受付カメラを起動しました。")
    except Exception as e:
        st.error(f"受付カメラの起動に失敗しました: {e}")



# コマンド実行関数（リアルタイムログ表示用、メール送信などで使用）
def run_command(cmd_name, cmd_args):
    st.session_state.active_action = cmd_name
    
    # ログ出力用のプレースホルダーを作成
    st.markdown(f"### 🔄 実行中: {cmd_name}")
    log_placeholder = st.empty()
    
    # Pythonのアンバッファモード (-u) でスクリプトを実行
    full_cmd = [sys.executable, "-u"] + cmd_args
    
    try:
        process = subprocess.Popen(
            full_cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            encoding='cp932',
            errors='replace'
        )
        st.session_state.running_process = process
        
        log_text = ""
        while True:
            line = process.stdout.readline()
            if not line and process.poll() is not None:
                break
            if line:
                log_text += line
                log_placeholder.text_area("実行ログ", value=log_text, height=250)
                time.sleep(0.02)
                
        rc = process.poll()
        if rc == 0:
            st.success(f"✨ {cmd_name} の実行が完了しました。")
        else:
            st.error(f"❌ エラーが発生しました (終了コード: {rc})。上のログを確認してください。")
            
    except Exception as e:
        st.error(f"プロセスの起動中にエラーが発生しました: {e}")
    finally:
        st.session_state.running_process = None
        st.session_state.active_action = None

# いずれかのプロセスが走っているかチェック
any_running = st.session_state.running_process is not None

# =========================================================
# 大項目 1: 名刺管理システム (上部いっぱいに大きく配置)
# =========================================================
with st.container(border=True):
    st.markdown("""
    <div class="section-title">📇 名刺管理システム（メイン画面）</div>
    <div class="section-desc">
        名刺画像から情報をAI読み込み（OCR）し、Excelデータの確認・修正・確定・削除、およびExcelファイルのエクスポートを行うための管理画面です。通常はこちらから名刺情報を登録します。
    </div>
    """, unsafe_allow_html=True)
    
    # ステータス表示
    status_class = "status-active" if app_running else "status-inactive"
    status_text = "稼働中" if app_running else "停止中"
    st.markdown(f"""
    <div class="status-container">
        システム状態: <span class="status-badge {status_class}">{status_text}</span>
    </div>
    """, unsafe_allow_html=True)
    
    # 起動/表示ボタン (枠の中に完全埋め込み)
    if app_running:
        if st.button("👉 名刺管理画面を開く (別タブで表示)", use_container_width=True, key="btn_open_app", type="primary"):
            webbrowser.open(f"http://localhost:{PORT_APP}")
    else:
        if st.button("🚀 名刺管理システムを起動する", use_container_width=True, key="btn_start_app", disabled=any_running, type="primary"):
            with st.spinner("Streamlitサーバーを起動中..."):
                subprocess.Popen([
                    sys.executable, "-m", "streamlit", "run", "app.py",
                    "--server.port", str(PORT_APP),
                    "--server.headless", "true"
                ])
                success = False
                for _ in range(12):
                    time.sleep(0.5)
                    if is_port_in_use(PORT_APP):
                        success = True
                        break
                
                if success:
                    st.success("起動に成功しました！別タブで管理画面を開きます。")
                    time.sleep(0.5)
                    webbrowser.open(f"http://localhost:{PORT_APP}")
                    st.rerun()
                else:
                    st.error("起動に時間がかかっています。しばらくしてから再度お試しください。")

st.write("") # スペース調整

# =========================================================
# 手動受付UI表示用のヘルパー関数 (スクロール＆検索＆クリック対応)
# =========================================================
def render_manual_reception_ui(excel_file, event_key):
    # セッション状態の初期キー定義
    search_key = f"search_query_{event_key}"
    
    if search_key not in st.session_state:
        st.session_state[search_key] = ""

    # 直接手動受付を表示
    st.markdown("### 👤 手動受付（参加者リスト）")
    st.caption("スキャンできない参加者が来た場合は、ここから名前をスクロール・検索して「参加」を押してください。")
    
    if os.path.exists(excel_file):
        try:
            try:
                df = event_config.safe_read_excel(excel_file)
            except Exception as e:
                raise Exception(f"名刺リストの読み込みに失敗しました: {e}")
            
            cols = event_config.resolve_column_names(df, event_key)
            id_col = cols["id_col"]
            name_col = cols["name_col"]
            seat_col = cols["seat_col"]
            company_col = cols["company_col"]
            attend_col = cols["attend_col"]
            status_col = cols["status_col"]
            
            # 必要な列がdfになければ空値やデフォルト値でその場に作成しKeyErrorを根本的に防ぐ
            if attend_col not in df.columns:
                df[attend_col] = 0
            else:
                df[attend_col] = df[attend_col].fillna(0)
                df[attend_col] = df[attend_col].replace('', 0)
                try:
                    df[attend_col] = df[attend_col].astype(int)
                except Exception:
                    pass

            if name_col not in df.columns:
                df[name_col] = ""
            df[name_col] = df[name_col].fillna("").astype(str)

            if seat_col not in df.columns:
                df[seat_col] = ""
            df[seat_col] = df[seat_col].fillna("").astype(str)

            if company_col not in df.columns:
                df[company_col] = ""
            df[company_col] = df[company_col].fillna("").astype(str)
            
            # 検索入力欄と「検索」ボタンを横並びにする
            col_search, col_search_btn = st.columns([7.5, 2.5])
            temp_search = col_search.text_input(
                "🔍 名前または会社名で検索:",
                value=st.session_state[search_key],
                key=f"search_input_{event_key}",
                placeholder="名前または会社名を入力",
                label_visibility="collapsed"
            ).strip()
            
            if col_search_btn.button("検索", key=f"btn_search_exec_{event_key}", use_container_width=True, type="primary"):
                st.session_state[search_key] = temp_search
                st.rerun()
                
            # もしEnterキーなどで st.session_state[f"search_input_{event_key}"] が直接変更された場合も反映する
            if temp_search != st.session_state[search_key]:
                st.session_state[search_key] = temp_search
            
            # フィルタリング
            filtered_df = df.copy()
            search_q = st.session_state[search_key]
            if search_q:
                filtered_df = filtered_df[
                    filtered_df[name_col].str.contains(search_q, case=False, na=False) |
                    filtered_df[company_col].str.contains(search_q, case=False, na=False)
                ]
                
                # 検索条件クリアボタンを表示
                if st.button("検索条件をクリア", key=f"btn_clear_search_{event_key}"):
                    st.session_state[search_key] = ""
                    st.rerun()
            
            # スクロール可能なコンテナで一覧表示
            with st.container(height=350):
                # ヘッダー行
                c_name, c_company, c_seat, c_status, c_btn = st.columns([2.5, 2.5, 1.5, 1.5, 2])
                c_name.write("**氏名**")
                c_company.write("**会社名**")
                seat_label = "**コース**" if event_key == "golf" else "**座席**"
                c_seat.write(seat_label)
                c_status.write("**出欠**")
                c_btn.write("**操作**")
                st.markdown("<hr style='margin: 5px 0 10px 0;'>", unsafe_allow_html=True)
                
                if filtered_df.empty:
                    st.info("該当する出席予定者は見つかりませんでした。")
                else:
                    # 参加者を表示
                    for idx, row in filtered_df.iterrows():
                        r_name, r_company, r_seat, r_status, r_btn = st.columns([2.5, 2.5, 1.5, 1.5, 2])
                        
                        target_id = row[id_col] if id_col in row else None
                        name = row[name_col]
                        company = row[company_col]
                        seat = row[seat_col]
                        is_attended = row[attend_col] == 1
                        
                        r_name.write(name)
                        r_company.write(company if company else "ー")
                        r_seat.write(seat if seat else "ー")
                        
                        if is_attended:
                            r_status.markdown("<span style='color: #15803d; font-weight: bold;'>🟢 出席済</span>", unsafe_allow_html=True)
                            if r_btn.button("取消", key=f"btn_cancel_{event_key}_{idx}", use_container_width=True):
                                if target_id is not None:
                                    event_config.safe_update_excel_by_id(excel_file, id_col, target_id, {attend_col: 0, status_col: "送信済み"})
                                st.rerun()
                        else:
                            r_status.markdown("<span style='color: #64748b;'>⚪ 未出席</span>", unsafe_allow_html=True)
                            if r_btn.button("参加", key=f"btn_attend_{event_key}_{idx}", type="primary", use_container_width=True):
                                if target_id is not None:
                                    event_config.safe_update_excel_by_id(excel_file, id_col, target_id, {attend_col: 1, status_col: "出席済"})
                                st.rerun()
            
            # 手動リロードボタン
            st.button("🔄 表示リストを更新する", key=f"btn_refresh_{event_key}", use_container_width=True)
            
        except Exception as e:
            st.error(f"手動受付リストの表示中にエラーが発生しました: {e}")
    else:
        st.info("データファイルが存在しません。名刺管理画面でデータを作成してください。")


# =========================================================
# 下部: 2カラムレイアウト（イベント個別ツール）
# =========================================================
col_kansha, col_golf = st.columns(2)

with col_kansha:
    # 大項目 2: 感謝の集い ツール
    with st.container(border=True):
        st.markdown("""
        <div class="section-title">🎪 感謝の集い ツール</div>
        <div class="section-desc">
            「感謝の集い」イベントに向けた案内ツールの実行、および来場者受付システム（カメラ・手動）の制御を行います。
        </div>
        """, unsafe_allow_html=True)
        
        with st.expander("📧 メール文面設定・プレビュー", expanded=False):
            render_template_editor_ui("kansha", "感謝の集い")
            
        st.write("") # 隙間調整
        
        # 起動ボタン
        col_btn_kansha1, col_btn_kansha2 = st.columns(2)
        with col_btn_kansha1:
            if st.button("📧 メール下書き作成", use_container_width=True, disabled=any_running, key="btn_email_kansha"):
                errs = validate_email_target("名刺リスト_感謝の集い.xlsx", "kansha")
                if errs:
                    st.session_state.validation_errors = errs
                    st.rerun()
                else:
                    run_command("QRコード生成＆メール下書き作成 (感謝の集い)", ["1_generate_and_email.py", "--event", "kansha"])
        with col_btn_kansha2:
            if st.button("📂 Excelでリストを開く", use_container_width=True, key="btn_open_excel_kansha"):
                excel_path = "名刺リスト_感謝の集い.xlsx"
                if os.path.exists(excel_path):
                    try:
                        os.startfile(excel_path)
                        st.success("Excelを起動しました。")
                    except Exception as e:
                        st.error(f"起動失敗: {e}")
                else:
                    st.error("ファイルがありません。")
            
        st.write("") # ボタン間の隙間
        
        if st.button("📹 受付カメラ起動 (感謝の集い)", use_container_width=True, disabled=any_running, key="btn_reception_kansha"):
            st.info("💡 別ウィンドウでカメラ画面だけが立ち上がります（黒いコンソール画面は非表示です）。終了時はカメラ画面上で ESC キーを押してください。")
            run_reception_camera("感謝の集い", "kansha")
            
        # 手動受付UI表示呼び出し (暗証番号ロック・検索実行ボタン内蔵)
        render_manual_reception_ui("名刺リスト_感謝の集い.xlsx", "kansha")

with col_golf:
    # 大項目 3: 懇親ゴルフ ツール
    with st.container(border=True):
        st.markdown("""
        <div class="section-title">⛳ 懇親ゴルフ ツール</div>
        <div class="section-desc">
            「懇親ゴルフ」イベントに向けた案内ツールの実行、および来場者受付システム（カメラ・手動）の制御を行います。
        </div>
        """, unsafe_allow_html=True)
        
        with st.expander("📧 メール文面設定・プレビュー", expanded=False):
            render_template_editor_ui("golf", "懇親ゴルフ")
            
        st.write("") # 隙間調整
        
        # 起動ボタン
        col_btn_golf1, col_btn_golf2 = st.columns(2)
        with col_btn_golf1:
            if st.button("📧 メール下書き作成", use_container_width=True, disabled=any_running, key="btn_email_golf"):
                errs = validate_email_target("名刺リスト_懇親ゴルフ.xlsx", "golf")
                if errs:
                    st.session_state.validation_errors = errs
                    st.rerun()
                else:
                    run_command("QRコード生成＆メール下書き作成 (懇親ゴルフ)", ["1_generate_and_email.py", "--event", "golf"])
        with col_btn_golf2:
            if st.button("📂 Excelでリストを開く", use_container_width=True, key="btn_open_excel_golf"):
                excel_path = "名刺リスト_懇親ゴルフ.xlsx"
                if os.path.exists(excel_path):
                    try:
                        os.startfile(excel_path)
                        st.success("Excelを起動しました。")
                    except Exception as e:
                        st.error(f"起動失敗: {e}")
                else:
                    st.error("ファイルがありません。")
            
        st.write("") # ボタン間の隙間
        
        if st.button("📹 受付カメラ起動 (懇親ゴルフ)", use_container_width=True, disabled=any_running, key="btn_reception_golf"):
            st.info("💡 別ウィンドウでカメラ画面だけが立ち上がります（黒いコンソール画面は非表示です）。終了時はカメラ画面上で ESC キーを押してください。")
            run_reception_camera("懇親ゴルフ", "golf")
            
        # 手動受付UI表示呼び出し (暗証番号ロック・検索実行ボタン内蔵)
        render_manual_reception_ui("名刺リスト_懇親ゴルフ.xlsx", "golf")


# 実行中のログ出力がある場合は、ページ最下部にログを常時表示させるレイアウトにする
if any_running:
    st.divider()
    st.info(f"💡 現在「{st.session_state.active_action}」を実行中です。処理が終わるまで他の操作は無効化されます。")

st.divider()

# フッター情報
st.markdown("""
<div style="text-align: center; color: #94a3b8; font-size: 0.8rem; padding: 1rem 0;">
    &copy; 2026 AI-OCR 名刺管理システム 統合ポータル
</div>
""", unsafe_allow_html=True)
