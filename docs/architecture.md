# PPTX Pattern Factory アーキテクチャ解説

この文書は、`pptx-pattern-factory-app` の内部構造を、非エンジニアでも追いやすいように整理したものです。

`README.md` は使い方の入口、この文書は「中で何が起きているか」を理解するための説明です。

## 1. 一言でいうと何の仕組みか

このアプリは、次の3段構えで PowerPoint を作る仕組みです。

1. Gemini が資料の構成案を `slide_plan JSON` として作る
2. Python がその JSON を検査する
3. Python が崩れにくい PowerPoint を描画する

重要なのは、AI が PowerPoint の細かな座標や余白を直接決めていないことです。

AI は主に、

- どのスライドタイプを使うか
- そのスライドにどんな内容を入れるか

を決めます。

一方で、実際の見た目は Python 側が担当します。

- 文字サイズ
- 色
- 図形
- 線
- 位置
- ロゴ
- フッター

これらを Python の renderer が決めるため、出力が崩れにくくなっています。

## 2. `.pptx` は何でできているか

`.pptx` は、感覚的には「ZIP の中に XML と画像が入っている形式」です。

代表的な中身は以下です。

- `ppt/slides/*.xml` - 各スライドの内容
- `ppt/slideLayouts/*` - レイアウト
- `ppt/slideMasters/*` - マスター
- `ppt/theme/theme1.xml` - 色とフォントテーマ
- `ppt/media/*` - ロゴや画像

つまり PowerPoint は、裏側では「配置情報を持った構造データ」です。

このため本アプリでは、PowerPoint を作る方法が2つあります。

### A. Python で一から描く

固定レイアウトをコードで描画します。

### B. 既存の PPTX を複製して中身だけ差し替える

複雑なレイアウトを完全再現したい場合に向いています。

`論点3.pptx` を元にした `issueResults` はこの方式です。

## 3. 全体の処理フロー

全体の流れは以下です。

### 3-1. 入力を読む

`streamlit_app.py` が UI からファイルを受け取ります。

テキスト抽出は `src\pptx_pattern_factory\prompting.py` が担当します。

対応している主な形式:

- `.txt`
- `.md`
- `.json`
- `.html`
- `.csv`
- `.pptx`
- `.pdf`
- `.docx`
- `.xlsx`

テキスト系は直接読み込み、Office / PDF 系は `markitdown` を使ってテキスト化します。

### 3-2. Gemini 用プロンプトを作る

`prompting.py` が次を束ねます。

- system prompt
- audience
- purpose
- desired slide count
- tone
- source materials
- extra context

system prompt の本体は `prompts\system_prompt_pptx.md` です。

### 3-3. Gemini が `slide_plan JSON` を返す

`src\pptx_pattern_factory\gemini_client.py` が Gemini API を呼びます。

API キーはコードに埋め込まず、環境変数から取得します。

- `GEMINI_API_KEY`
- `GOOGLE_API_KEY`

Gemini が返すのは文章ではなく、次のような構造化 JSON です。

```json
{
  "slides": [
    {
      "type": "title",
      "title": "...",
      "notes": "..."
    },
    {
      "type": "compare",
      "title": "...",
      "leftItems": ["..."],
      "rightItems": ["..."],
      "notes": "..."
    }
  ]
}
```

### 3-4. JSON を検査する

`src\pptx_pattern_factory\validation.py` が検査します。

ここでは主に以下を見ます。

- `type` がサポート対象か
- 必須フィールドが揃っているか
- タイトルや本文が長すぎないか
- pattern ごとの件数制約を守っているか
- `notes` が空でないか

### 3-5. Renderer が PPTX を描く

`src\pptx_pattern_factory\renderer.py` が本体です。

各 `type` に応じて、

- `_render_title()`
- `_render_content()`
- `_render_compare()`
- `_render_kpi()`
- `_render_issue_results()`

などの専用関数が呼ばれます。

### 3-6. 出力

最終的に `.pptx` が作られます。

必要に応じて PowerPoint COM を使って JPG 化し、見た目確認も行います。

## 4. 何がどこで決まるのか

### 4-1. 構成案はどこで決まるか

主に `prompts\system_prompt_pptx.md` です。

ここには、どのような内容ならどの `type` を選ぶべきかが書かれています。

例:

- 冒頭サマリーなら `frontSummary`
- 比較なら `compare`
- KPI なら `kpi`
- FAQ なら `faq`
- 論点整理なら `issueResults`

つまり、AI が `type` を選ぶ際の誘導ルールはここです。

### 4-2. テンプレート / レイアウトはどこで決まるか

最終的な分岐は `renderer.py` の `_render_slide()` です。

ここで `slide.type` を見て、

- `frontSummary` なら `_render_front_summary()`
- `content` なら `_render_content()`
- `projectOverview` なら `_render_project_overview()`
- `projectApproach` なら `_render_project_approach()`
- `timeline` なら `_render_timeline()`
- `issueResults` なら `_render_issue_results()`

のように描画方式を切り替えています。

つまり、

- どの type 候補を AI に選ばせるか → `system_prompt_pptx.md`
- 選ばれた type をどう描くか → `renderer.py`

という分担です。

### 4-3. IBM テーマはどこで決まるか

主な関係ファイルは以下です。

- `assets\themes\ibm-japan-2025.json`
- `assets\branding\ibm-logo.png`
- `src\pptx_pattern_factory\presets.py`
- `streamlit_app.py`
- `src\pptx_pattern_factory\models.py`

`ibm-japan-2025.json` に、

- primary color
- secondary color
- accent color
- font family
- footer
- ロゴ参照
- base template 参照
- layout index 対応

が入っています。

`presets.py` がそれを読み込み、`streamlit_app.py` で `Built-in theme` として選べるようにしています。

現在の IBM preset では、

- `assets\templates\ibm-base-template.pptx` を開く
- 既存スライドを取り除く
- その deck が持つ slide master / slide layouts / theme / media を残したまま
- 各 `type` に応じた layout を選んで新規スライドを追加する

という流れになっています。

### 4-4. 文字数制約はどこか

2段あります。

#### AI への指示

`prompts\system_prompt_pptx.md`

#### 実際の検査

`src\pptx_pattern_factory\validation.py`

例:

- `title`: 45文字以内
- `subhead`: 60文字以内
- `issueResults.items[].issue`: 24文字以内
- `issueResults.items[].result`: 180文字以内

### 4-5. 文字サイズ・色・位置はどこか

基本は `renderer.py` です。

固定 pattern では、たとえば次のようにコードで直接指定しています。

- `font_size=30`
- `Inches(0.8), Inches(2.0)` のような座標
- `self.settings.primary_color`

ただし `issueResults` は少し違います。

- 配置と元のサイズ感 → `assets\templates\ronten-issue-template.pptx`
- 色・フォント上書き → `renderer.py`

## 5. このシステムの2種類のテンプレート

## 5-1. 固定 renderer 型

通常の pattern はこの方式です。

例:

- `title`
- `content`
- `compare`
- `timeline`
- `kpi`

特徴:

- Python が一から描く
- 増やしやすい
- 制御しやすい
- 複雑なレイアウトの完全再現は少し大変

## 5-2. テンプレ複製型

`issueResults` がこの方式です。

元テンプレ:

- `assets\templates\ronten-issue-template.pptx`

特徴:

- 元PPTXを複製する
- 中の文字だけ差し替える
- 複雑なレイアウトをそのまま活かせる
- 完全再現に強い
- テンプレートの shape 順序に依存する

## 6. `issueResults` は内部でどう動いているか

これは `論点3.pptx` を元に追加した pattern です。

### 6-1. 入力 JSON

`examples\issue_results_slide_plan.json` にあるように、

- `title`
- `summary`
- `centralQuestion`
- `items` 7件

を受け取ります。

各 item は以下を持ちます。

- `no`
- `issue`
- `result`

### 6-2. 描画の流れ

`renderer.py` の `_render_issue_results()` が担当します。

#### 手順1. 元テンプレを読む

`assets\templates\ronten-issue-template.pptx` を読みます。

#### 手順2. スライドの shape を丸ごと複製する

テンプレの図形群を新しい出力スライドにコピーします。

再利用されるもの:

- 背景
- 角丸の箱
- 区切り線
- 論点列
- 検討結果列
- 番号丸

#### 手順3. 差し替え対象に文字を入れる

主な差し替え対象:

- タイトル枠
- 要約枠
- 中央の問い
- 7行分の論点
- 7行分の検討結果

#### 手順4. IBM 色とフォントを上書きする

例:

- 番号丸 → IBM blue
- タイトル帯 → IBM blue
- 論点列の色 → IBM theme に寄せる
- フォント → `Arial`

つまり、

- 構図 → 元PPTX
- ブランド → IBM テーマ

です。

### 6-3. この方式の注意点

`issueResults` は shape の順序を前提にしています。

たとえば `slide.shapes[5]` がタイトル枠、`slide.shapes[6]` が要約枠、という前提で差し替えています。

そのため、テンプレ側の構造を大きく変えた場合は `renderer.py` 側も見直しが必要です。

## 7. 主要ファイルの役割

### `streamlit_app.py`

UI 本体です。

役割:

- ファイルアップロード
- Gemini prompt 生成
- JSON 表示 / 編集
- Render Settings 管理
- Built-in theme 選択
- Render 実行

### `src\pptx_pattern_factory\prompting.py`

入力ファイルからテキストを抜き、Gemini に渡す prompt を作ります。

役割:

- ファイル読み込み
- `markitdown` 呼び出し
- source bundle 作成
- Gemini 用 prompt 組み立て

### `src\pptx_pattern_factory\gemini_client.py`

Gemini API を呼びます。

役割:

- API キー取得
- API キー状態の表示
- Gemini クライアント作成
- `generate_slide_plan_json()` 実行

### `src\pptx_pattern_factory\models.py`

Pydantic モデルです。

主なもの:

- `Slide`
- `SlidePlan`
- `RenderSettings`

加えて、JSON の読み込みや一部正規化も担当します。

### `src\pptx_pattern_factory\validation.py`

JSON の安全確認です。

役割:

- type の妥当性確認
- 必須フィールド確認
- 文字数確認
- pattern ごとの件数制約確認

### `src\pptx_pattern_factory\renderer.py`

描画エンジン本体です。

役割:

- PowerPoint 生成
- base template deck の読み込み
- template deck からの全スライド削除と再構成
- 固定レイアウト pattern の描画
- theme 適用
- `issueResults` のテンプレ複製描画
- 1〜4ページ由来の template-clone 描画（`frontSummary`, `agenda`, `projectOverview`, `projectApproach`）

### `src\pptx_pattern_factory\presets.py`

theme preset の読み込みと保存です。

役割:

- `assets\themes\*.json` の読み込み
- `assets\branding\*` のロゴ解決
- `assets\templates\*.pptx` の base template 解決
- ユーザー保存 preset の load/save/delete

### `src\pptx_pattern_factory\cli.py`

CLI 版です。

利用できる主なコマンド:

- `build-prompt`
- `generate`
- `validate`
- `render`

### `assets\pattern-manifest.json`

pattern の定義一覧です。

各 type ごとに、

- required fields
- optional fields

を持ちます。

### `assets\themes\ibm-japan-2025.json`

IBM テーマ定義です。

含むもの:

- 色
- フォント
- フッター
- ロゴ asset 名

### `assets\templates\ronten-issue-template.pptx`

`issueResults` 用の元テンプレです。

### `examples\sample_slide_plan.json`

通常 pattern 群のサンプルです。

### `examples\issue_results_slide_plan.json`

`issueResults` 専用サンプルです。

## 8. 設計の本質

このシステムは、3層に分かれています。

### 構成層

何ページにして、どの `type` を選ぶか  
→ `prompts\system_prompt_pptx.md`

### 検査層

その JSON が危なくないか  
→ `validation.py`

### 描画層

実際に PowerPoint にする  
→ `renderer.py`

そして描画層の中に、

- 固定描画
- テンプレ複製描画

の2方式があります。

## 9. 追加するときの考え方

### 9-1. テーマを増やす

主に追加するもの:

- `assets\themes\*.json`
- `assets\branding\*`

多くの場合、コード変更は不要です。

### 9-2. 固定レイアウトを増やす

主に触るもの:

- `assets\pattern-manifest.json`
- `prompts\system_prompt_pptx.md`
- `validation.py`
- `renderer.py`

### 9-3. 完全再現テンプレを増やす

主に触るもの:

- `assets\templates\*.pptx`
- `renderer.py`
- `template_inspector.py`

この方式では、PowerPoint でテンプレを作ってから Python で差し替えるのが本筋です。

追加前には、次の CLI で speaker notes と見えているテキストを先に確認できます。

```powershell
python -m pptx_pattern_factory.cli inspect-template .\path\to\template.pptx
```

speaker notes に「どの pattern に足したいか」が書かれていれば、その情報を優先して扱えます。  
notes が空なら、見えているテキストから近い pattern を推定する補助として使えます。

## 10. 現時点の課題

`issueResults` はすでに動いていますが、改善余地もあります。

- 右列本文が少し長くなりやすい
- 現テンプレは IBM らしさと少しズレる装飾感がある
- shape index 依存なので、テンプレ変更時は注意が必要

ただし、「完全再現寄りにしたい」という目的にはかなり合った方式です。

## 11. どこから読めばいいか

用途ごとのおすすめの読み順は以下です。

### 全体像を知りたい

1. `README.md`
2. この `docs\architecture.md`

### AI から出力までの流れを知りたい

1. `streamlit_app.py`
2. `src\pptx_pattern_factory\prompting.py`
3. `src\pptx_pattern_factory\gemini_client.py`
4. `src\pptx_pattern_factory\validation.py`
5. `src\pptx_pattern_factory\renderer.py`

### `issueResults` だけ深く知りたい

1. `examples\issue_results_slide_plan.json`
2. `assets\templates\ronten-issue-template.pptx`
3. `src\pptx_pattern_factory\renderer.py` の `_render_issue_results()`
4. `src\pptx_pattern_factory\validation.py`

