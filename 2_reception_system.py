import os
import argparse
import time
import sys
import cv2
import pandas as pd
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import event_config

# コマンドライン引数の解析
parser = argparse.ArgumentParser(description="イベント当日受付システム (QRコードスキャン)")
parser.add_argument("--event", required=True, choices=["kansha", "golf"], help="イベント名 (kansha: 感謝の集い, golf: 懇親ゴルフ)")
args = parser.parse_args()

# イベントの設定
if args.event == "kansha":
    event_title = "Reception - Kansha" # 文字化け防止のためアルファベットタイトル
    excel_file = "名刺リスト_感謝の集い.xlsx"
else:
    event_title = "Reception - Golf" # 文字化け防止のためアルファベットタイトル
    excel_file = "名刺リスト_懇親ゴルフ.xlsx"

# Excelファイルの存在チェック
if not os.path.exists(excel_file):
    print(f"エラー: {excel_file} が見つかりません。名刺管理画面でデータを作成してください。")
    sys.exit(1)

# 日本語メッセージ描画＆自動横幅拡張関数
def create_reception_frame(frame, text1, text2, font_size=32, color=(255, 255, 255)):
    """カメラフレームの上部に黒バナーを追加し、必要に応じて左右に黒余白を追加して横幅を拡張し、日本語テキストを描画する"""
    # Windowsの標準フォントパス
    font_path = "C:\\Windows\\Fonts\\meiryo.ttc"
    if not os.path.exists(font_path):
        font_path = "C:\\Windows\\Fonts\\msgothic.ttc"
        
    try:
        font = ImageFont.truetype(font_path, font_size)
        font_sub = ImageFont.truetype(font_path, int(font_size * 0.75)) # 2行目は少し小さく
    except Exception:
        font = ImageFont.load_default()
        font_sub = ImageFont.load_default()
        
    # テキストのピクセルサイズ測定用ダミー
    dummy_img = Image.new('RGB', (10, 10))
    dummy_draw = ImageDraw.Draw(dummy_img)
    
    # 各テキストのバウンディングボックスを取得して横幅を計測
    bbox1 = dummy_draw.textbbox((0, 0), text1, font=font)
    w1 = bbox1[2] - bbox1[0]
    
    bbox2 = dummy_draw.textbbox((0, 0), text2, font=font_sub)
    w2 = bbox2[2] - bbox2[0]
    
    # 必要な最大幅（左右に各30pxの余白を追加）
    required_width = max(w1, w2) + 60
    
    # 元フレームのサイズ
    orig_height, orig_width, _ = frame.shape
    
    # はみ出る場合は、左右に黒余白を追加して横幅を拡張する
    if required_width > orig_width:
        pad_width = (required_width - orig_width) // 2
        left_pad = np.zeros((orig_height, pad_width, 3), dtype=np.uint8)
        right_pad = np.zeros((orig_height, pad_width, 3), dtype=np.uint8)
        extended_frame = np.hstack((left_pad, frame, right_pad))
    else:
        extended_frame = frame.copy()
        
    # 上部に高さ140pxの黒バナー（ヘッダー）を結合 (文字を大きくするため高さを拡張)
    header_height = 140
    header = np.zeros((header_height, extended_frame.shape[1], 3), dtype=np.uint8)
    combined_frame = np.vstack((header, extended_frame))
    
    # OpenCV画像(BGR)をPIL(RGB)に変換
    cv2_rgb = cv2.cvtColor(combined_frame, cv2.COLOR_BGR2RGB)
    pil_img = Image.fromarray(cv2_rgb)
    draw = ImageDraw.Draw(pil_img)
    
    # 中央寄せで文字を描画する
    final_width = combined_frame.shape[1]
    x1 = max(20, (final_width - w1) // 2)
    x2 = max(20, (final_width - w2) // 2)
    
    # 描画
    draw.text((x1, 25), text1, font=font, fill=color)
    draw.text((x2, 80), text2, font=font_sub, fill=color)
    
    # PILからOpenCV(BGR)に戻す
    return cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR), header_height

def main():
    # Windowsコンソールでの文字化け防止のため、コードページをUTF-8に変更
    if os.name == 'nt':
        os.system('chcp 65001 > nul')
        
    # 音声合成システムの初期化
    try:
        import win32com.client
        speaker = win32com.client.Dispatch("SAPI.SpVoice")
    except Exception as e:
        speaker = None
        print(f"音声合成システムの初期化に失敗しました: {e}")

    print(f"【{event_title}】を起動しています...")
    print(f"対象ファイル: {excel_file}")
    print("--------------------------------------------------")
    
    # Excelデータの読み込み
    try:
        df = event_config.safe_read_excel(excel_file)
    except Exception as e:
        print(f"データファイル読み込みエラー: {e}")
        sys.exit(1)
        
    cols = event_config.resolve_column_names(df, args.event)
    name_col = cols["name_col"]
    seat_col = cols["seat_col"]
    company_col = cols["company_col"]
    attend_col = cols["attend_col"]
    id_col = cols["id_col"]
    status_col = cols["status_col"]
    
    # 列初期化
    if attend_col not in df.columns:
        df[attend_col] = 0
    else:
        df[attend_col] = df[attend_col].fillna(0).astype(int)
        
    # QRコード検出器の初期化
    detector = cv2.QRCodeDetector()
    
    # カメラの初期化 (デフォルトカメラ)
    cap = cv2.VideoCapture(0)
    
    # 重複読み込み防止用のクールダウン
    last_scanned = ""
    last_scanned_time = 0
    COOLDOWN_SECONDS = 3.0
    last_reload_time = time.time()
    RELOAD_INTERVAL_SECONDS = 30.0

    # 画面上部バナーの表示メッセージ・状態管理用変数
    display_message1 = "QRコードを受付カメラにかざしてください。"
    display_message2 = "反応しない場合やQRコードをお忘れの方は、お近くのスタッフへお声がけください。"
    message_color = (255, 255, 255) # 白色 (RGB)
    message_expiry_time = 0.0 # メッセージの有効期限

    # tkinterを使ってモニターの解像度を取得する
    try:
        import tkinter as tk
        root = tk.Tk()
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        root.destroy()
    except Exception:
        # 取得失敗時はデフォルトでフルHD
        screen_width = 1920
        screen_height = 1080

    # OpenCV ウィンドウの作成と全画面設定 (WND_PROP_FULLSCREEN)
    cv2.namedWindow(event_title, cv2.WINDOW_NORMAL)
    cv2.setWindowProperty(event_title, cv2.WND_PROP_FULLSCREEN, cv2.WINDOW_FULLSCREEN)

    print("受付スキャン待機中...")

    while True:
        current_time = time.time()
        
        # 定期的なExcelデータの再読み込み (裏で手動受付が更新された場合を反映)
        if (current_time - last_reload_time) > RELOAD_INTERVAL_SECONDS:
            try:
                df = event_config.safe_read_excel(excel_file)
                last_reload_time = current_time
            except Exception:
                pass

        # メッセージ表示期限が切れたら待機状態に戻す
        current_time = time.time()
        if current_time > message_expiry_time:
            display_message1 = "QRコードを受付カメラにかざしてください。"
            display_message2 = "反応しない場合やQRコードをお忘れの方は、お近くのスタッフへお声がけください。"
            message_color = (255, 255, 255) # 白色 (RGB)

        ret = False
        frame = None
        if cap.isOpened():
            ret, frame = cap.read()
            
        if ret and frame is not None:
            # 鏡像反転を解除
            # QRコードの検出とデコード
            data, bbox, _ = detector.detectAndDecode(frame)
            
            if data:
                current_time = time.time()
                # 重複読み込みクールダウン判定
                if data != last_scanned or (current_time - last_scanned_time) > COOLDOWN_SECONDS:
                    last_scanned = data
                    last_scanned_time = current_time
                    
                    # 参加者の検索
                    results = df[df[id_col].astype(str) == str(data)]
                    if not results.empty:
                        idx = results.index[0]
                        name = df.loc[idx, name_col]
                        company = df.loc[idx, company_col] if company_col in df.columns else ""
                        comp_prefix = f"{company}　" if company else ""
                        seat_val = str(df.loc[idx, seat_col]).strip() if pd.notna(df.loc[idx, seat_col]) and str(df.loc[idx, seat_col]).strip() != "" else "未定"
                        
                        seat_label = "テーブルは" if args.event == "kansha" else "コースは"
                        seat_label_jp = "テーブル" if args.event == "kansha" else "コース"

                        # 出欠の更新（重複受付チェック付き）
                        if df.loc[idx, attend_col] == 1:
                            # 既に受付済の場合：表示は新規受付時と全く同じ（緑色、歓迎メッセージ、音声案内）にするが、Excelの更新はスキップ
                            display_message1 = f"{seat_label} 【 {seat_val} 】 です。"
                            display_message2 = f"{comp_prefix}{name} 様、ご来場いただきありがとうございます。"
                            message_color = (0, 255, 0) # 緑色 (RGB)
                            message_expiry_time = time.time() + 5.0
                            print(f"\n【受付成功（重複）】 {name} 様 (ID: {data}) が来場されました（既に受付済）。")
                            print(f"👉 【{seat_label_jp}案内】 {seat_val}")
                            
                            # 音声案内 (非同期 & 前の音声をクリア)
                            if speaker:
                                try:
                                    if args.event == "kansha":
                                        speak_text = f"{seat_val} のテーブルです。"
                                    else:
                                        speak_text = f"本日はご来場ありがとうございます。コースは {seat_val} になります。"
                                    speaker.Speak(speak_text, 3)
                                except Exception as e:
                                    print(f"音声出力エラー: {e}")
                        else:
                            try:
                                success = event_config.safe_update_excel_by_id(excel_file, id_col, data, {attend_col: 1, status_col: "出席済"})
                                if success:
                                    # 現在のメモリ上のdfにも反映しておく(次回ループ用)
                                    df.loc[idx, attend_col] = 1
                                    df.loc[idx, status_col] = "出席済"
                                    
                                    display_message1 = f"{seat_label} 【 {seat_val} 】 です。"
                                    display_message2 = f"{comp_prefix}{name} 様、ご来場いただきありがとうございます。"
                                    message_color = (0, 255, 0) # 緑色 (RGB)
                                    message_expiry_time = time.time() + 5.0
                                    print(f"\n【受付成功】 {name} 様 (ID: {data}) が来場されました。")
                                    print(f"👉 【{seat_label_jp}案内】 {seat_val}")
                                    
                                    # 音声案内 (非同期 & 前の音声をクリア)
                                    if speaker:
                                        try:
                                            if args.event == "kansha":
                                                speak_text = f"{seat_val} のテーブルです。"
                                            else:
                                                speak_text = f"本日はご来場ありがとうございます。コースは {seat_val} になります。"
                                            speaker.Speak(speak_text, 3)
                                        except Exception as e:
                                            print(f"音声出力エラー: {e}")
                                else:
                                    raise PermissionError("更新対象が見つからないか競合に敗れました")
                            except Exception as e:
                                display_message1 = "⚠️ 警告: Excelファイルの更新に失敗しました。"
                                display_message2 = "出欠ステータスの保存に失敗しました。"
                                message_color = (255, 0, 0) # 赤色 (RGB)
                                message_expiry_time = time.time() + 5.0
                                print(f"\n⚠️ 警告: 出欠ステータスを保存できませんでした。詳細: {e}")
                    else:
                        # 見つからなかった場合、直前に追加された可能性があるので一度だけ再読み込みしてリトライ
                        try:
                            df = event_config.safe_read_excel(excel_file)
                            last_reload_time = time.time()
                            results = df[df[id_col].astype(str) == str(data)]
                        except Exception:
                            results = pd.DataFrame()
                            
                        if not results.empty:
                            # 見つかったのでループをコンティニューして次フレームで処理させる(クールダウン回避のためlast_scannedをリセット)
                            last_scanned = ""
                            continue
                            
                        display_message1 = "❌ エラー: 未登録のQRコードです。"
                        display_message2 = f"読み取りデータ: {data}"
                        message_color = (255, 0, 0) # 赤色 (RGB)
                        message_expiry_time = time.time() + 5.0
                        print(f"\n❌ 【エラー】 未登録のQRコードです (読み取りデータ: {data})")
                        
                        # 音声案内 (非同期 & 前の音声をクリア)
                        if speaker:
                            try:
                                speaker.Speak("未登録のコードです。", 3)
                            except Exception as e:
                                print(f"音声出力エラー: {e}")
            
            # メッセージ描画＆自動横幅拡張したフレームを生成 (フォントサイズを32に拡大)
            combined_frame, header_height = create_reception_frame(
                frame, display_message1, display_message2, font_size=32, color=message_color
            )
            
            # 操作案内を中央に描画 (ESCの表記は一般参加者の誤操作防止のため非表示)
            text_scan = "Scan QR Code"
            font_face = cv2.FONT_HERSHEY_SIMPLEX
            font_scale = 0.8
            thickness = 2
            (tw, th), _ = cv2.getTextSize(text_scan, font_face, font_scale, thickness)
            tx = (combined_frame.shape[1] - tw) // 2
            ty = header_height + 40
            cv2.putText(combined_frame, text_scan, (tx, ty), font_face, font_scale, (0, 255, 0), thickness)
            
            # 【全画面表示 ＆ 中央配置ロジック】
            # モニター解像度の黒色背景を作成
            fullscreen_frame = np.zeros((screen_height, screen_width, 3), dtype=np.uint8)
            
            h, w, _ = combined_frame.shape
            # カメラ映像が画面サイズを超える場合は縮小
            if h > screen_height or w > screen_width:
                scale = min(screen_height / h, screen_width / w)
                combined_frame = cv2.resize(combined_frame, (int(w * scale), int(h * scale)))
                h, w, _ = combined_frame.shape
                
            # 中央にはめ込む
            y_offset = (screen_height - h) // 2
            x_offset = (screen_width - w) // 2
            fullscreen_frame[y_offset:y_offset+h, x_offset:x_offset+w] = combined_frame
            
            cv2.imshow(event_title, fullscreen_frame)
        else:
            # カメラが使えない場合はダミーのウィンドウを表示
            dummy_img = np.zeros((300, 500, 3), dtype=np.uint8)
            dummy_frame, header_height = create_reception_frame(
                dummy_img, display_message1, display_message2, font_size=28, color=message_color
            )
            
            text_offline = "Camera offline"
            font_face = cv2.FONT_HERSHEY_SIMPLEX
            font_scale = 0.8
            thickness = 2
            (tw, th), _ = cv2.getTextSize(text_offline, font_face, font_scale, thickness)
            tx = (dummy_frame.shape[1] - tw) // 2
            ty = header_height + 50
            cv2.putText(dummy_frame, text_offline, (tx, ty), font_face, font_scale, (0, 0, 255), thickness)
            
            # 【全画面表示 ＆ 中央配置ロジック (ダミー画面用)】
            fullscreen_frame = np.zeros((screen_height, screen_width, 3), dtype=np.uint8)
            h, w, _ = dummy_frame.shape
            y_offset = (screen_height - h) // 2
            x_offset = (screen_width - w) // 2
            fullscreen_frame[y_offset:y_offset+h, x_offset:x_offset+w] = dummy_frame
            
            cv2.imshow(event_title, fullscreen_frame)
            
        key = cv2.waitKey(1) & 0xFF
        
        # Sキー: カメラウィンドウを最小化し、裏のブラウザ（手動受付メニュー）を表示する
        if key == ord('s') or key == ord('S'):
            try:
                import win32gui
                hwnd = win32gui.FindWindow(None, event_title)
                if hwnd:
                    win32gui.ShowWindow(hwnd, 6) # 6 は SW_MINIMIZE (最小化)
                    print("\n[情報] Sキーにより受付カメラ画面を最小化しました。")
            except Exception as e:
                print(f"最小化エラー: {e}")
            
        # ESCキー: 終了
        elif key == 27:
            print("\n受付システムを終了します。")
            break

    if cap.isOpened():
        cap.release()
    cv2.destroyAllWindows()

if __name__ == "__main__":
    main()
