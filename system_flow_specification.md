# AI-OCR 名刺管理 ＆ 受付システム：プログラム詳細フロー設計書

本ドキュメントは、「感謝の集い」および「懇親ゴルフ」における名刺画像の取り込み・一覧化、QRコードの生成、Outlookメール下書き作成、引続きイベント当日のカメラ受付・座席案内に至るシステム全体について、**プログラムおよびデータの視点（処理フロー、データ遷移、スクリプト間の関係）**から詳細に可視化したものです。

---

## 1. システム全体構成とデータ相関
本システムは、名刺画像のインポートから当日の出席確認まで、Excelファイルをデータストア（データベース）の主軸として機能し、各種Pythonスクリプトおよび外部API・ツールと連携しています。

### システムコンポーネント連携図
```mermaid
graph TD
    %% スタイル定義
    classDef script fill:#dbeafe,stroke:#2563eb,stroke-width:2px,color:#1e3a8a;
    classDef db fill:#fef08a,stroke:#ca8a04,stroke-width:2px,color:#713f12;
    classDef ext fill:#f3f4f6,stroke:#4b5563,stroke-width:2px,color:#1f2937;
    classDef folder fill:#ecfdf5,stroke:#059669,stroke-width:2px,color:#065f46;

    %% フォルダ・ファイル群
    folder1["📁 auto_import_感謝の集い/<br>📁 auto_import_懇親ゴルフ/"]:::folder
    folder2["📁 images/<br>(OCR完了名刺退避フォルダ)"]:::folder
    folder3["📁 qr_codes/<br>(イベント別QRコード格納)"]:::folder
    
    excel["📊 名刺リスト_感謝の集い.xlsx<br>📊 名刺リスト_懇親ゴルフ.xlsx"]:::db
    json_tpl["📄 mail_templates.json<br>(メール本文テンプレート)"]:::db
    
    %% プログラム
    app["💻 app.py<br>(Streamlit: 名刺管理/OCR)"]:::script
    menu["💻 menu_web.py<br>(Streamlit: 統合ポータル/手動受付)"]:::script
    script_mail["⚙️ 1_generate_and_email.py<br>(CLI: QR生成/下書き作成)"]:::script
    script_rec["⚙️ 2_reception_system.py<br>(OpenCV: カメラ受付/画面表示)"]:::script

    %% 外部連携
    gemini["☁️ Gemini API<br>(AI-OCR解析)"]:::ext
    outlook["📧 Microsoft Outlook<br>(win32com連携)"]:::ext
    camera["📷 Webカメラ<br>(QR読込)"]:::ext
    speech["🔊 Windows SAPI<br>(合成音声案内)"]:::ext

    %% リレーション
    folder1 -->|未確定画像の検知| app
    app -->|OCR解析リクエスト| gemini
    gemini -->|JSONテキスト| app
    app -->|画像移動| folder2
    app -->|データ追加・ステータス更新| excel
    
    menu -->|コマンド実行トリガー| script_mail
    menu -->|競合防止しつつ手動更新| excel
    
    excel -->|未送信データの抽出| script_mail
    json_tpl -->|テンプレート読み込み| script_mail
    script_mail -->|QR画像保存| folder3
    script_mail -->|Outlook操作/下書き保存/インライン画像埋込| outlook
    script_mail -->|ステータス更新: 送信済み| excel
    
    camera -->|QR映像| script_rec
    script_rec -->|ID照合 / 30秒自動再読込| excel
    script_rec -->|出欠更新: 出席済 / 競合回避| excel
    script_rec -->|座席・音声案内| speech
```

---

## 2. フェーズ別詳細フロー

システムは大きく分けて以下の3つのフェーズで動作します。それぞれのプログラム内部の制御フローは以下の通りです。

### 【フェーズ 1】 名刺取り込み・AI-OCR・一覧化
Forms等の外部から収集した名刺画像ファイル、もしくはドラッグ＆ドロップされた名刺画像をGemini APIで解析し、Excelデータベースに登録するまでのフローです。

```mermaid
sequenceDiagram
    autonumber
    actor Operator as オペレーター
    participant App as app.py (Streamlit)
    participant Gemini as Gemini API
    participant Excel as Excelデータベース
    participant Dir as フォルダ (auto_import / images)

    Note over Operator, Dir: [名刺の取り込み ＆ OCR実行]
    alt 自動フォルダ監視からインポート
        Operator ->> Dir: auto_import_イベント フォルダに画像を配置
        Operator ->> App: 「フォルダから自動読込を実行」をクリック
        App ->> Dir: フォルダ内の新規画像をスキャン
    else 手動ドラッグ＆ドロップ
        Operator ->> App: UI上のエリアに画像をドロップ
    end
    
    App ->> App: 一時読み込みファイル (temp_load_*) の作成 (Excelの競合・ロック防止)
    App ->> Gemini: 名刺画像を送信 (構造化データ抽出プロンプト付き)
    Gemini -->> App: 会社名・氏名・住所・電話・メール等のJSONデータ
    App ->> Dir: 画像を images/ フォルダへ移動・リネーム ([日時]_[氏名].png)
    App ->> Excel: ステータス「未確定」として行データを追記 (保存)

    Note over Operator, Dir: [目視確認 ＆ 確定処理]
    Operator ->> App: 一覧画面の「確認」ボタンをクリック (詳細画面へ遷移)
    App -->> Operator: 画面左：名刺画像 / 画面右：抽出テキスト入力フォームを表示
    Operator ->> App: OCR誤認識を目視確認し、手動で修正
    Operator ->> App: 「確定」ボタンをクリック
    App ->> Excel: 対象行のステータスを「未確定 🟡」から「確定 🟢」に更新・保存
    App -->> Operator: 一覧画面へ戻り、該当行を緑色で強調表示
```

> [!NOTE]
> **Excel排他制御・競合防止策 (app.py)**
> ユーザーがExcelファイルを開いたままだとPythonプロセスからの書き込みでエラー（PermissionError）となるため、読み込み時には一時ファイル (`temp_load_*`) を自動生成してデータを取得し、書き込み時には例外処理を挟んで速やかにクローズする安全設計が組み込まれています。

---

### 【フェーズ 2】 QRコード生成 ＆ メール下書き作成
名刺リストに登録された「確定 🟢」ステータスの参加者データに対し、1対1でユニークなQRコードを自動生成し、Outlook経由でテーブル案内入りの招待メールの下書きを作成するフローです。

```mermaid
flowchart TD
    %% スタイル定義
    classDef start_end fill:#f3f4f6,stroke:#374151,stroke-width:2px;
    classDef process fill:#eff6ff,stroke:#3b82f6,stroke-width:2px;
    classDef decision fill:#fff7ed,stroke:#ea580c,stroke-width:2px;

    Start([1_generate_and_email.py 起動]):::start_end
    ReadExcel[1. Excelファイルを読み込み]:::process
    InitOutlook[2. Windows COM接続経由で Outlookアプリ起動]:::process
    ReadTemplate[3. mail_templates.json から本文を取得]:::process
    
    LoopStart{4. レコードを1行ずつループ}:::decision
    CheckStatus{5. ステータスが<br>送信済み / 出席済 以外か?}:::decision
    CheckFields{6. 必須項目が存在するか?<br>ID, 氏名, メール, 座席/コース}:::decision
    
    GenQR[7. ID文字列のみを埋め込んだ<br>QRコード画像を生成]:::process
    SaveQR[8. qr_codes/ フォルダへ保存]:::process
    
    CreateMail[9. Outlookで新規メール作成]:::process
    FillMail[10. 送信先・CC設定<br>本文プレースホルダー置換<br>{name}, {seat}, {c_id}]:::process
    AttachQR[11. 生成したQR画像を添付]:::process
    EmbedQR[12. 本文内の cid 参照を用いて<br>QRコードをメール本文内にインライン表示]:::process
    SaveDraft[13. Outlookの「下書き」へ保存<br>※自動送信はせず安全に保存]:::process
    UpdateExcel[14. Excelのステータスを<br>「送信済み」へ更新]:::process
    
    LoopEnd{15. 全レコードの処理完了?}:::decision
    End([処理終了・サマリー表示]):::start_end

    Start --> ReadExcel
    ReadExcel --> InitOutlook
    InitOutlook --> ReadTemplate
    ReadTemplate --> LoopStart
    
    LoopStart --> CheckStatus
    CheckStatus -- No (既に送信済/出席済) --> LoopStart
    CheckStatus -- Yes (未送信) --> CheckFields
    
    CheckFields -- 欠損あり --> Warning[警告ログ出力 & スキップ]:::process
    Warning --> LoopStart
    
    CheckFields -- 正常 --> GenQR
    GenQR --> SaveQR
    SaveQR --> CreateMail
    CreateMail --> FillMail
    FillMail --> AttachQR
    AttachQR --> EmbedQR
    EmbedQR --> SaveDraft
    SaveDraft --> UpdateExcel
    UpdateExcel --> LoopEnd
    
    LoopEnd -- No (次行へ) --> LoopStart
    LoopEnd -- Yes --> End
```

> [!TIP]
> **Outlookの安全なインライン画像埋め込み**
> メールが受信された際に「画像のダウンロード」を要求されるのを防ぐため、生成したQRコードをメールに添付 (`Attachments.Add`) し、その添付ファイルにコンテンツID（Content-ID: `cid`）を割り当てることで、HTML形式のメール本文中に自動的に画像を埋め込んでレンダリングさせる処理を実行しています。

---

### 【前日確認（配席チェック）】
イベント前日に、参加者データにおいてテーブル（座席）割り当てが漏れなく行われているかを検証するフローです。

```mermaid
sequenceDiagram
    autonumber
    actor Operator as オペレーター
    participant Portal as menu_web.py (管理ポータル)
    participant Excel as Excelデータベース (感謝の集い)

    Operator ->> Portal: 「前日確認」ボタンをクリック
    Portal ->> Excel: safe_read_excel() を用いて安全にデータを読み込み
    Portal ->> Portal: 「座席」列に空白（NaN, None, 空文字）が存在するかスキャン
    
    alt 空白がある場合（一部または全部）
        Portal -->> Operator: 🟡 [警告ダイアログ表示]<br>「テーブル欄が空白もしくは一部空白です」
    else すべて埋まっている場合
        Portal -->> Operator: 🟢 [準備完了ダイアログ表示]<br>「準備完了です！受付カメラを起動できます。」
    end
```

> [!NOTE]
> **前日確認の目的**
> 当日受付でQRコードを読み取った際に、テーブル案内が「未定」のままになってしまう参加者を事前に防ぐためのチェック機能です。

---

### 【フェーズ 3】 イベント当日受付（QRコードスキャン ＆ テーブル案内）
イベント当日の受付PCで実行される、Webカメラを使用した出席確認およびテーブル座席（またはゴルフコース）案内を行うリアルタイム処理フローです。

#### 1. 受付カメラ起動時の安全確認フロー
```mermaid
sequenceDiagram
    autonumber
    actor Operator as オペレーター
    participant Portal as menu_web.py (管理ポータル)
    participant Excel as Excelデータベース (感謝の集い)
    participant RecSys as 2_reception_system.py (カメラ受付)

    Operator ->> Portal: 「受付カメラ起動」ボタンをクリック
    Portal ->> Excel: safe_read_excel() でテーブル欄をスキャン
    
    alt テーブル欄に空白がある場合
        Portal -->> Operator: ⚠️ [起動確認ダイアログ表示]<br>「テーブル欄に空白があります。このまま受付カメラを起動しますか？」
        
        alt 「いいえ」を押下
            Operator ->> Portal: 「いいえ」をクリック
            Portal -->> Operator: ダイアログを閉じてキャンセル
        else 「はい」を押下
            Operator ->> Portal: 「はい」をクリック
            Portal ->> RecSys: 受付カメラシステムを安全に起動 (2_reception_system.py)
        end
    else テーブル欄がすべて埋まっている場合
        Portal ->> RecSys: ダイアログを挟まずに即座に受付カメラを起動
    end
```

#### 2. 当日カメラ受付処理フロー
```mermaid
sequenceDiagram
    autonumber
    actor Participant as 参加者
    participant Camera as Webカメラ
    participant RecSys as 2_reception_system.py
    participant Excel as Excelデータベース
    participant Speech as 合成音声 (SAPI)

    Note over RecSys, Excel: [初期起動 ＆ Excel同期ループ]
    RecSys ->> Excel: 初期起動時、Excelリスト全体をメモリ上に読み込み
    loop 30秒周期
        RecSys ->> Excel: バックグラウンド自動再読み込み (手動受付による他PCでの更新をリアルタイム同期)
    end

    Note over Participant, Speech: [QRコードスキャン ＆ 出欠処理]
    Participant ->> Camera: 招待メールのQRコードをカメラにかざす
    Camera ->> RecSys: リアルタイム映像フレームの送信
    RecSys ->> RecSys: cv2.QRCodeDetector() によるQRコード検出・ID取得
    
    alt 重複スキャン防止 (クールダウン)
        Note over RecSys: 過去3秒以内に読み取ったIDと同一の場合、処理をスキップ
    end

    RecSys ->> RecSys: メモリ上のExcelデータからIDを検索
    
    alt 【例外】メモリ上にIDが見つからない場合 (直前に手動追加された等)
        RecSys ->> Excel: Excelファイルを強制再読込して最終チェック
    end

    alt 【パターンA】未出席の場合 (出欠 = 0)
        RecSys ->> Excel: safe_update_excel_by_id() を実行<br>(出欠=1, ステータス=出席済 へ安全にマージ保存)
        RecSys ->> RecSys: メモリ上のフラグも同期 (出欠=1)
        RecSys -->> Participant: 🟢 [緑画面表示]<br>「テーブル【A-12】です。〇〇様、ご来場ありがとうございます」
        RecSys ->> Speech: 「A-12 のテーブルです。」 (音声発声)
    
    else 【パターンB】既に受付済みの場合 (出欠 = 1)
        RecSys -->> Participant: 🟢 [緑画面表示 (1回目と同じ表示)]<br>「テーブル【A-12】です。〇〇様、ご来場ありがとうございます」
        RecSys ->> Speech: 「A-12 のテーブルです。」 (音声発声)
        
    else 【パターンC】未登録IDの場合
        RecSys -->> Participant: 🔴 [赤画面表示 (エラー)]<br>「エラー: 未登録のQRコードです」
        RecSys ->> Speech: 「未登録のコードです。」 (音声発声)
    end

    Note over RecSys: 受付結果の画面表示 5秒経過後
    RecSys ->> RecSys: 待機画面へ自動復帰<br>(「QRコードを受付カメラにかざしてください」)
```

---

## 3. プログラムにおける堅牢性と安全設計のポイント

本システムは、限られたWindows環境において正確かつ安全に動作するよう、プログラムレベルで以下の対策を行っています。

| 対策項目 | 実装内容 | プログラム上のメリット |
| :--- | :--- | :--- |
| **Excelデータ競合回避** | `event_config.safe_update_excel_by_id()` による**アトミックなマージ保存**。書き込み直前に最新のExcelファイルを読み込んで差分を統合した上で上書き保存。 | 手動受付画面（Streamlit）とカメラ受付（OpenCV）が同時に動作して更新をかけた場合でも、一方の書き込みがもう一方の変更を上書きして消去してしまう（先祖返り）トラブルを防ぎます。 |
| **フェイルセーフな検索** | IDがメモリ上に見つからない場合、例外処理としてその場で一度だけExcelファイルを強制再読込するリトライ処理を実装。 | 受付の直前に手動登録されたばかりの参加者でも、再起動することなくカメラ受付で正常に検知できます。 |
| **鏡像反転とクールダウン** | カメラプレビュー時の鏡像（反転）を考慮したQRスキャン。同一人物のQRの連続検出をガードする**3.0秒間のクールダウンタイマー** | スキャンの感度が良すぎて、カメラの前に立っている間に「受付完了」の案内音声と画面表示が何度も繰り返し実行されてしまう現象を防止します。 |
| **日本語対応とフォントの代替** | Windowsの `meiryo.ttc`（メイリオ）または `msgothic.ttc` を指定してPIL経由でOpenCV描画。フォントがない場合は `ImageFont.load_default()` へ安全にフォールバック。 | OpenCV標準の日本語描画エラー（豆腐文字・文字化け）を完全に防ぎ、高解像度のディスプレイ上でも「誰でも読める美しい案内テキスト」を安定して表示します。 |
| **音声合成との連携** | Windows標準 of `SAPI.SpVoice` (COM) を非同期スレッド (`Speak(..., 3)`) で呼び出し。 | 音声読み上げ中にプログラムがフリーズすることなく、次の人の受付動作を並行して受け付けられます。 |

---
*本フロー図およびドキュメントは、システム全体の引継ぎや仕様説明用としてそのままご利用いただけます。*
