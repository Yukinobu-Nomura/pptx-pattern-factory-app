# pptx-pattern-factory-app

GAS を使わずに、`Gemini -> JSON slide plan -> Python renderer -> .pptx` の流れで資料を作るためのローカルアプリです。

詳細な内部構造は `docs\architecture.md` を参照してください。
Git の考え方、ブランチ、壊れた時の戻し方は `docs\git-and-migration-guide.md` を参照してください。

## 役割対応

- `prompts\system_prompt_pptx.md` -> 旧 `system prompt_v3.md`
- `streamlit_app.py` -> 旧 `index.html`
- `src\pptx_pattern_factory\renderer.py` -> 旧 `コード.gs`
- `pyproject.toml` -> 実行環境定義

## 使い方

```powershell
pip install -e .[dev]
streamlit run .\streamlit_app.py
```

Gemini API キーはコードへ直書きせず、環境変数で設定します。

```powershell
$env:GEMINI_API_KEY="your-api-key"
streamlit run .\streamlit_app.py
```

`GOOGLE_API_KEY` でも動きますが、推奨は `GEMINI_API_KEY` です。

CLI でも使えます。

```powershell
python -m pptx_pattern_factory.cli validate .\examples\sample_slide_plan.json
python -m pptx_pattern_factory.cli render .\examples\sample_slide_plan.json .\outputs\sample.pptx
python -m pptx_pattern_factory.cli build-prompt --input .\examples\sample_source.txt --output .\outputs\prompt.txt
python -m pptx_pattern_factory.cli inspect-template .\assets\templates\ronten-issue-template.pptx
```

IBM 向けの見た目は、実テンプレートから抽出した `assets\themes\ibm-japan-2025.json` と
`assets\branding\ibm-logo.png` を使って、Streamlit の `Built-in theme` から適用できます。
IBM preset では `assets\templates\ibm-base-template.pptx` も参照し、
**slide master / slide layout / theme / media を持つ deck を土台にして** 出力できます。
その上で、pattern ごとの描画や `issueResults` のテンプレ複製を重ねる構成です。

現在は、元 deck の 1〜4 ページをもとにした次の pattern も使えます。

- `frontSummary`
- `agenda`（template-clone版）
- `projectOverview`
- `projectApproach`

## 重要な考え方

- AI は `slide plan` を作るだけ
- Python は fixed layout renderer と validation を担当する
- 崩れにくさは、pattern ごとの専用描画関数で担保する
- API キーは source code や JSON に保存しない
- テンプレ取り込み前には `inspect-template` で speaker notes と見えているテキストを確認できる
