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
elif args.event in ["B", "golf"]:
    excel_file = "名刺リスト_懇親ゴルフ.xlsx"
    qr_sub_dir = "event_golf"
    event_key = "golf"
else:
    excel_file = "participants.xlsx"
    qr_sub_dir = ""
    event_key = "kansha"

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
seat_col = cols["seat_col"]
status_col = cols["status_col"]

# 件数カウント用変数
total_rows = len(df)
success_count = 0
skip_count = 0
errors = []

for index, row in df.iterrows():
    c_id = str(row[id_col]).strip() if pd.notna(row[id_col]) else ""
    name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
    email = str(row[email_col]).strip() if pd.notna(row[email_col]) else ""
    seat = str(row[seat_col]).strip() if pd.notna(row[seat_col]) else ""
    status = str(row.get("ステータス", "")).strip()
    
    # 既に下書き作成（送信済み）または出席済みの場合はスキップ（二重作成の防止）
    if status in ["送信済み", "出席済"]:
        print(f"情報: {name if name else '氏名不明'} 様は既に送信済みまたは出席済みのためスキップしました。")
        skip_count += 1
        continue
    
    # 必須項目のチェック
    if not c_id or c_id == "nan":
        err_msg = f"行 {index+2} ({name if name else '氏名不明'} 様) - IDが未設定のためスキップしました。"
        print(f"警告: {err_msg}")
        errors.append(err_msg)
        skip_count += 1
        continue
    if not name or name == "nan":
        err_msg = f"行 {index+2} - 氏名が未設定のためスキップしました。"
        print(f"警告: {err_msg}")
        errors.append(err_msg)
        skip_count += 1
        continue
    if not email or email == "nan":
        err_msg = f"行 {index+2} ({name} 様) - メールアドレスが未設定のためスキップしました。"
        print(f"警告: {err_msg}")
        errors.append(err_msg)
        skip_count += 1
        continue
        
    # 座席のチェック（感謝の集い以外は必須）
    if event_key != "kansha":
        if not seat or seat == "nan":
            err_msg = f"行 {index+2} ({name} 様) - 座席が未設定のためスキップしました。管理画面から座席を登録してください。"
            print(f"警告: {err_msg}")
            errors.append(err_msg)
            skip_count += 1
            continue
    else:
        # 感謝の集いで座席が未設定（"nan" や None など）の場合は空文字に統一
        if not seat or seat == "nan":
            seat = ""
    
    try:
        # --- ① QRコードの生成 ---
        qr = qrcode.QRCode(version=1, box_size=10, border=4)
        qr.add_data(c_id)  # スキャンを高速にするためIDのみを埋め込む
        qr.make(fit=True)
        
        img = qr.make_image(fill_color="black", back_color="white")
        qr_path = os.path.join(qr_dir, f"{c_id}_{name}.png")
        img.save(qr_path)
        
        # --- ② Outlookで個別メール作成 ---
        mail = outlook.CreateItem(0)
        mail.To = email
        
        # テンプレートの取得
        template = get_mail_template(event_key)
        
        # 件名と本文のプレースホルダー置換
        try:
            subject_text = template["subject"].format(name=name, seat=seat, c_id=c_id)
        except Exception:
            subject_text = template["subject"]
            
        except Exception as e:
            print(f"警告: テンプレートのフォーマットに失敗しました。デフォルト文面を使用します。({e})")
            fallback_template = event_config.DEFAULT_MAIL_TEMPLATES.get(event_key, event_config.DEFAULT_MAIL_TEMPLATES["kansha"])
            try:
                body_text = fallback_template["body"].format(name=name, seat=seat, c_id=c_id)
            except Exception:
                body_text = fallback_template["body"]
            
        # 改行を <br> に変換し、HTMLメールとして構築
        qr_filename = f"{c_id}_{name}.png"
        html_body_content = body_text.replace('\r\n', '\n').replace('\n', '<br>')
        
        # QRコード画像タグ
        img_tag = f'<img src="cid:{qr_filename}" alt="QR Code" style="width: 200px; height: 200px; vertical-align: middle;">'
        
        # 本文中の（ファイル名.png）の部分を画像タグに置換（全角・半角括弧対応）
        target_text_zen = f"（{qr_filename}）"
        target_text_han = f"({qr_filename})"
        
        if target_text_zen in html_body_content:
            html_body_content = html_body_content.replace(target_text_zen, img_tag)
        elif target_text_han in html_body_content:
            html_body_content = html_body_content.replace(target_text_han, img_tag)
        else:
            # 記述がない場合は、フォールバックとして本文の最下部に挿入
            html_body_content = html_body_content + f"<br><br>{img_tag}"
            
        html_body = f"""
        <html>
          <body>
            <p>{html_body_content}</p>
          </body>
        </html>
        """
        
        # 先に件名と本文を設定する（重要）
        mail.Subject = subject_text
        mail.HTMLBody = html_body
        
        # 後から画像を添付し、Content-ID（ファイル名と完全一致させる）を設定してインラインとして紐づける
        attachment = mail.Attachments.Add(qr_path)
        attachment.PropertyAccessor.SetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001F", 
            qr_filename
        )
        
        # 【重要】最初は確認のため「下書き保存」にします。
        # 完全に自動送信したい場合は、下の「mail.Save()」を消して「mail.Send()」にしてください。
        mail.Save() 
        print(f"作成完了: {name} 様 ({email}) -> 座席: {seat}")
        success_count += 1
        if "ステータス" in df.columns:
            df.loc[index, "ステータス"] = "送信済み"
    except Exception as e:
        err_msg = f"行 {index+2} ({name} 様) - メール作成中にエラーが発生しました: {e}"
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
