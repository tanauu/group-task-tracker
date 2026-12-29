# グループ業務管理表（Excelの雛形）

グループ内の業務を、毎日30分の会議で管理するためのExcelです。**業務台帳に1回入力すると**、会議用の一覧、ガントチャート、担当者の負荷、KPI、議事録、月次報告まで自動で更新されます。

マクロは使っていません。日本語版と英語版があります。

![会議ビュー](docs/meeting.png)

> [!IMPORTANT]
> このリポジトリは公開しています。置くのは雛形だけです。**実際の業務や人の名前を入力したファイルは登録せず**、社内の保存場所で使ってください。

## ダウンロード

ファイルを開き、右上の下向き矢印（Download raw file）を押します。

| 用途 | 日本語版 | English |
|---|---|---|
| 本番用（空欄） | [グループ業務管理表.xlsx](templates/グループ業務管理表.xlsx) | [Group_Task_Tracker.xlsx](templates/Group_Task_Tracker.xlsx) |
| 確認用（サンプル14件） | [グループ業務管理表_サンプル入り.xlsx](templates/グループ業務管理表_サンプル入り.xlsx) | [Group_Task_Tracker_Sample.xlsx](templates/Group_Task_Tracker_Sample.xlsx) |

## 使い始める

1. Excelで開き、黄色い帯が出たら「編集を有効にする」を押す
2. 「設定」で依頼者・担当者・業務種別・KPI目標・会社の休日を入れる。左上が「設定チェック：問題ありません」になれば完了
3. 「業務台帳」の「＋ 新規登録」を押し、業務を入力する
4. 会議では「会議ビュー」を開き、上から順に確認する
5. 会議の後に「議事録」を開き、メールかチャットに貼り付ける

詳しい操作は、ファイル内の「使い方」シートにあります。メンバーは「1. まずこれだけ」だけ読めば始められます。

## できること

| 知りたいこと | シート |
|---|---|
| 今日、何を確認すべきか | 会議ビュー（期限の早い順、アラートつき） |
| 議事録を作りたい | 議事録（メール用の本文と表、チャット用の文章を自動で作成） |
| 期限がどこで重なるか | ガントチャート（表示期間は1〜12か月） |
| 誰に仕事を頼めるか | 担当者別（今後4週間の負荷率） |
| どの種類の業務が弱いか | 業務種別別 |
| 目標を達成しているか | 月次KPI（OTD / FCA / FTR） |
| 仕事はたまっているか | 推移グラフ |
| なぜ遅れるのか | 原因分析（パレート図） |
| 報告資料がほしい | 月次報告（A4横3ページ、PDF出力用） |

<details>
<summary>議事録・ガントチャート・原因分析の画面を見る</summary>

![議事録](docs/minutes.png)

![ガントチャート](docs/gantt.png)

![原因分析](docs/causes.png)

</details>

## メールから業務を登録する（任意）

Outlookでメールにフラグを付けると、Power Automateが受付箱（Microsoft Lists）に業務を自動で追加します。設定方法は「[メールからワンクリック業務登録 設定手順](docs/outlook-power-automate.md)」にあります。実際の環境ではまだ試していない手順です。

## KPIの定義

| 指標 | 意味 |
|---|---|
| OTD | 調整後の期限までに完了した割合（調整後が空欄なら当初の期日） |
| FCA | 当初の完了期日までに完了した割合 |
| FTR | 完了した業務のうち、初回確認が「OK」だった割合 |

完了日は「依頼者がOKした日」です。Cancelledは対象外です。

## 新しい版に移し替える

1. 新しい版の空欄のファイルを開く
2. 前の版の「業務台帳」のB〜Q列を、同じ位置に**値だけ**貼り付ける
3. 「設定」の黄色のセルも、同じ位置に値だけ貼り付ける（**基準日は除く**）

版ごとの変更点は [CHANGELOG.md](CHANGELOG.md) にあります。v1.0.0〜v1.3.0は、Excelでアラートなどの色が出ないため使わないでください。

## 知っておくこと

- 業務台帳は1,000件までです
- シートは数式を守るために保護しています。パスワードはありません（「校閲」→「シート保護の解除」）
- 同じファイルを複数人で開いているとき、担当者などの切り替えは全員の画面に反映されます
- 画像は表示の例です。Excelの種類によって、見た目が少し変わります

## 雛形を変更する

Excelを直接直さず、スクリプトから作り直します。

```
pip install -r requirements.txt
python build.py            # dist/ に作成
python tests/regression.py # dist/ を自動テスト（51項目、LibreOfficeが必要）
python build.py --release  # templates/ を更新
```

| ファイル | 内容 |
|---|---|
| `src/tracker_ja.py` | Excelを作るスクリプト（機能はここで変更する） |
| `src/translations_en.json` | 英語版の訳語 |
| `src/translate.py` | 日本語版のスクリプトを英語版に置き換える |
| `tests/regression.py` | 回帰テスト（仮のデータで計算結果を確かめる） |

1. `src/tracker_ja.py` を変更する。文言を足したら `src/translations_en.json` にも訳を足す
2. 自動テストに合格したら、`dist/` のファイルをExcelで開いて確認する。項目は「[回帰テストの項目](docs/regression-test.md)」にある
3. `--release` で `templates/` を更新し、Excelで一度開いて上書き保存する（数式の計算結果を保存するため）
4. `CHANGELOG.md` に変更内容を書き、版番号のタグを付ける

---

## English

An Excel template for running a team's tasks in a daily 30-minute meeting. Fill in the **Task Log** once, and the meeting view, Gantt chart, workload, KPIs, cause analysis, meeting minutes and monthly report update automatically. No macros.

1. Download [Group_Task_Tracker.xlsx](templates/Group_Task_Tracker.xlsx), or the [sample](templates/Group_Task_Tracker_Sample.xlsx) to look around first
2. Fill in **Settings** until the top left shows "Settings check: no problems"
3. Click **+ New task** in the Task Log and enter your tasks

See the **How to Use** sheet in the file for details. Do not upload files containing real task data to this repository.
