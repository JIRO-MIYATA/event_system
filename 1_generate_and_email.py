import os
import sys
import argparse
import qrcode
import pandas as pd
import win32com.client as win32

# コマンドライン引数の解析
parser = argparse.ArgumentParser(description="QRコードの生成と案内メールの下書き作成を行います。")
parser.add_argument("--event", type=str, choices=["A", "B", "kansha", "golf"], default=None,
                    help="対象のイベントを指定します (kansha または golf)。")
args = parser.parse_args()

import json
import event_config

# データの読み込み
if args.event in ["A", "kansha"]:
    excel_file = "名刺リスト_感謝の集い.xlsx"
    qr_sub_dir = "event_kansha"
    event_key = "kansha"
    temp_attach_dir = "mail_temp_感謝の集い"
elif args.event in ["B", "golf"]:
    excel_file = "名刺リスト_懇親ゴルフ.xlsx"
    qr_sub_dir = "event_golf"
    event_key = "golf"
    temp_attach_dir = "mail_temp_懇親ゴルフ"
else:
    excel_file = "participants.xlsx"
    qr_sub_dir = ""
    event_key = "kansha"
    temp_attach_dir = "mail_temp_感謝の集い"

# 追加添付ファイル（mail_temp_* フォルダ内）の確認と取得
extra_attachments = []
if os.path.exists(temp_attach_dir):
    for f in os.listdir(temp_attach_dir):
        f_path = os.path.abspath(os.path.join(temp_attach_dir, f))
        if os.path.isfile(f_path):
            extra_attachments.append(f_path)
if extra_attachments:
    print(f"情報: 追加添付ファイルフォルダ（{temp_attach_dir}）から {len(extra_attachments)} 個のファイルを検出しました: {[os.path.basename(f) for f in extra_attachments]}")

# テンプレートの読み込み関数
def get_mail_template(event_name):
    template_file = "mail_templates.json"
    
    if os.path.exists(template_file):
        try:
            with open(template_file, "r", encoding="utf-8") as f:
                templates = json.load(f)
                if event_name in templates:
                    return templates[event_name]
        except Exception as e:
            print(f"警告: テンプレートの読み込みに失敗しました ({e})。デフォルト値を使用します。")
            
    return event_config.DEFAULT_MAIL_TEMPLATES.get(event_name, event_config.DEFAULT_MAIL_TEMPLATES["kansha"])

if not os.path.exists(excel_file):
    print(f"エラー: {excel_file} が見つかりません。")
    sys.exit(1)

try:
    df = event_config.safe_read_excel(excel_file)
except Exception as e:
    print(f"エラー: Excelファイルの読み込みに失敗しました ({e})")
    sys.exit(1)

# QRコードの保存フォルダ作成
qr_dir = os.path.abspath(os.path.join("qr_codes", qr_sub_dir))
os.makedirs(qr_dir, exist_ok=True)

# Outlookの起動
try:
    outlook = win32.Dispatch('outlook.application')
except Exception as e:
    print(f"エラー: Outlookの起動に失敗しました。Outlookがインストールされているか確認してください。({e})")
    sys.exit(1)

print(f"【{excel_file}】からQRコードの生成とメール準備を開始します...")

# カラム名解決
cols = event_config.resolve_column_names(df, event_key)
id_col = cols["id_col"]
name_col = cols["name_col"]
email_col = cols["email_col"]
cc_col = cols.get("cc_col", "CCメールアドレス")
seat_col = cols["seat_col"]
company_col = cols["company_col"]
status_col = cols["status_col"]

# 件数カウント用変数
total_rows = len(df)
success_count = 0
skip_count = 0
errors = []

for index, row in df.iterrows():
    # 氏名または会社名が空欄（または凡例行）の場合は対象外として自動スキップ
    if not event_config.is_valid_participant(row, name_col, company_col):
        name_disp = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        if name_disp and "凡例" not in name_disp:
            print(f"情報: 行 {index+2} ({name_disp}) - 会社名または氏名が未入力のためスキップしました。")
        skip_count += 1
        continue

    c_id = str(row[id_col]).strip() if id_col in row.index and pd.notna(row[id_col]) else ""
    name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
    email = str(row[email_col]).strip() if email_col in row.index and pd.notna(row[email_col]) else ""
    if email.lower() == "nan":
        email = ""

    cc_email = str(row[cc_col]).strip() if cc_col in row.index and pd.notna(row[cc_col]) else ""
    if cc_email.lower() == "nan":
        cc_email = ""

    seat = str(row[seat_col]).strip() if seat_col and seat_col in row.index and pd.notna(row[seat_col]) else ""
    company = str(row[company_col]).strip() if company_col in row.index and pd.notna(row[company_col]) else ""
    if company == "nan":
        company = ""
    status = str(row.get("ステータス", "")).strip()

    # 既に下書き作成（送信済み）または出席済みの場合はスキップ（二重作成の防止）
    if status in ["送信済み", "出席済"]:
        print(f"情報: {company} {name} 様は既に送信済みまたは出席済みのためスキップしました。")
        skip_count += 1
        continue
    
    # 必須項目のチェック（感謝の集いのみID必須）
    if event_key == "kansha" and (not c_id or c_id == "nan"):
        err_msg = f"行 {index+2} ({company} {name} 様) - IDが未設定のためスキップしました。"
        print(f"警告: {err_msg}")
        errors.append(err_msg)
        skip_count += 1
        continue
        
    # メールアドレス（To）とCCメールアドレスの両方が空の場合は送信先がないためスキップ
    if not email and not cc_email:
        err_msg = f"行 {index+2} ({company} {name} 様) - メールアドレス欄およびCCメールアドレス欄が両方とも未設定のためスキップしました。"
        print(f"警告: {err_msg}")
        errors.append(err_msg)
        skip_count += 1
        continue
    
    # ゴルフ・感謝の集いともテーブル/コースが未設定でも空文字として許容
    if not seat or seat == "nan":
        seat = ""
    
    try:
        qr_path = None
        qr_filename = None
        
        # --- ① QRコードの生成（感謝の集いのみ） ---
        if event_key == "kansha":
            qr = qrcode.QRCode(version=1, box_size=10, border=4)
            qr.add_data(c_id)  # スキャンを高速にするためIDのみを埋め込む
            qr.make(fit=True)
            
            img = qr.make_image(fill_color="black", back_color="white")
            qr_filename = f"{c_id}_{name}.png"
            qr_path = os.path.join(qr_dir, qr_filename)
            img.save(qr_path)
        
        # --- ② Outlookで個別メール作成 ---
        mail = outlook.CreateItem(0)
        
        # メールアドレス欄はToへ、CCメールアドレス欄はCCへ設定
        if email:
            mail.To = email
        if cc_email:
            mail.CC = cc_email
        
        # テンプレートの取得
        template = get_mail_template(event_key)
        
        # 件名と本文のプレースホルダー置換
        try:
            subject_text = template["subject"].format(name=name, seat=seat, c_id=c_id, company=company)
        except Exception:
            subject_text = template["subject"]
            
        try:
            body_text = template["body"].format(name=name, seat=seat, c_id=c_id, company=company)
        except Exception as e:
            print(f"警告: テンプレートのフォーマットに失敗しました。デフォルト文面を使用します。({e})")
            fallback_template = event_config.DEFAULT_MAIL_TEMPLATES.get(event_key, event_config.DEFAULT_MAIL_TEMPLATES["kansha"])
            try:
                body_text = fallback_template["body"].format(name=name, seat=seat, c_id=c_id, company=company)
            except Exception:
                body_text = fallback_template["body"]
            
        # 改行を <br> に変換し、HTMLメールとして構築
        html_body_content = body_text.replace('\r\n', '\n').replace('\n', '<br>')
        
        if event_key == "kansha" and qr_filename:
            # QRコード画像タグ
            img_tag = f'<img src="cid:{qr_filename}" alt="QR Code" style="width: 200px; height: 200px; vertical-align: middle;">'
            target_text_zen = f"（{qr_filename}）"
            target_text_han = f"({qr_filename})"
            
            if target_text_zen in html_body_content:
                html_body_content = html_body_content.replace(target_text_zen, img_tag)
            elif target_text_han in html_body_content:
                html_body_content = html_body_content.replace(target_text_han, img_tag)
            else:
                html_body_content = html_body_content + f"<br><br>{img_tag}"
        else:
            # 懇親ゴルフなどQR不要の場合は、余分な括弧表記が残っていれば除去
            if c_id:
                html_body_content = html_body_content.replace(f"（{c_id}_{name}.png）", "").replace(f"({c_id}_{name}.png)", "")
            
        html_body = f"""
        <html>
          <body>
            <p>{html_body_content}</p>
          </body>
        </html>
        """
        
        # 先に件名と本文を設定する
        mail.Subject = subject_text
        mail.HTMLBody = html_body
        
        # 感謝の集いのみQRコード画像を添付（インライン埋め込み）
        if event_key == "kansha" and qr_path and os.path.exists(qr_path):
            attachment = mail.Attachments.Add(qr_path)
            attachment.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", 
                qr_filename
            )
        
        # 追加添付ファイル（mail_temp_* フォルダ内のファイル）を追加添付
        for attach_path in extra_attachments:
            if os.path.exists(attach_path):
                mail.Attachments.Add(attach_path)
        
        # 下書き保存
        mail.Save() 
        
        to_disp = email if email else "(Toなし)"
        cc_disp = f" [CC: {cc_email}]" if cc_email else ""
        att_disp = f" [添付: {len(extra_attachments)}件]" if extra_attachments else ""
        if event_key == "golf":
            print(f"作成完了: {company} {name} 様 -> To: {to_disp}{cc_disp}{att_disp} [QRなし]")
        else:
            print(f"作成完了: {company} {name} 様 -> To: {to_disp}{cc_disp}{att_disp} [テーブル: {seat}]")
            
        success_count += 1
        if "ステータス" in df.columns:
            df.loc[index, "ステータス"] = "送信済み"
    except Exception as e:
        err_msg = f"行 {index+2} ({company} {name} 様) - メール作成中にエラーが発生しました: {e}"
        print(f"エラー: {err_msg}")
        errors.append(err_msg)
        skip_count += 1

# Excelの更新保存
if success_count > 0:
    try:
        df.to_excel(excel_file, index=False)
        print(f"Excelファイル（{excel_file}）のステータスを「送信済み」に更新しました。")
    except PermissionError:
        print(f"\n⚠️ 【警告】Excelファイル（{excel_file}）が他のアプリで開かれているため、ステータスを更新できませんでした。ファイルを閉じてから再度実行してください。")
    except Exception as e:
        print(f"\n❌ 【エラー】Excelファイルの保存中にエラーが発生しました: {e}")

# 結果のサマリー表示
print("\n" + "="*50)
print("              QRコード生成・メール作成 結果")
print("="*50)
print(f"対象Excelファイル  : {excel_file}")
print(f"総リスト件数        : {total_rows} 件")
print(f"メール作成成功      : {success_count} 件")
print(f"スキップ（未設定等）: {skip_count} 件")
print("="*50)

if errors:
    print("\n【エラー・スキップの内訳】")
    for err in errors:
        print(f" - {err}")
    print("="*50)

print("\nすべての処理が完了しました。Outlookの「下書き」フォルダを確認してください。")
