# Git と大きな改修の進め方

この文書は、`pptx-pattern-factory-app` を安全に育てるための、初心者向けの Git 運用メモです。

特に、今後予定している

- `スライドテンプレ.pptx` を土台にする
- slide master / slide layouts / theme をそのまま使う

という **中〜大規模の変更** を、今の安定版を壊さずに進めるための考え方を整理しています。

## 1. 結論

このプロジェクトでは、次の形で進めるのが安全です。

1. 今の安定版を `main` に保存する
2. 大きな変更は別ブランチで進める
3. うまくいかなければ `main` に戻る

つまり、**今の「いい感じ」の状態をセーブしてから実験する** という考え方です。

## 2. 用語をやさしく言うと

### Git

ファイルの履歴を保存する仕組みです。

### commit

セーブポイントです。

「この時点の状態を残す」という単位です。

### branch

別の作業レーンです。

たとえば、

- `main` = 安定版
- `template-master-migration` = 実験版

のように分けられます。

### GitHub

Git の履歴をクラウドにも置く場所です。

ローカル Git だけでも役立ちますが、GitHub に push すると、

- PC が壊れても戻せる
- どこからでも取り出せる
- 将来の比較がしやすい

という利点があります。

## 3. このプロジェクトの現在の設計

現時点の安定版は、次の考え方で動いています。

### 現在の安定版

- Gemini が `slide_plan JSON` を作る
- Python が JSON を検査する
- Python が各スライドを描く

詳細は `docs\architecture.md` を参照してください。

### 現在の IBM 対応

現時点では、**出力PPTX全体が IBM の slide master / layout / theme を持っているわけではありません。**

代わりに、

- 色
- フォント
- ロゴ
- フッター

を renderer が各スライドに直接反映しています。

### 例外

`issueResults` だけは、`論点3.pptx` を元にしたテンプレ複製方式です。

ただしこれも、現時点では「テンプレ内のスライド構図を再利用している」のであって、デッキ全体の slide master / layout を基盤にしているわけではありません。

## 4. 次にやりたい大きな変更

ユーザー希望としては、今後の出力PPTXはすべて、

- `スライドテンプレ.pptx` の slide master
- `スライドテンプレ.pptx` の slide layouts
- `スライドテンプレ.pptx` の theme
- `スライドテンプレ.pptx` の media

を持った状態にしたい、というものです。

これは **可能** ですが、今の renderer の起点を変える必要があります。

### 今の起点

```python
prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
```

つまり、空の新規PPTXから始めています。

### 変更後の理想

```python
prs = Presentation("assets/templates/スライドテンプレ.pptx")
```

または、テンプレPPTXを丸ごと複製したものを土台にして、

- 必要な layout を選ぶ
- placeholder を埋める
- 必要なら追加 shape を描く

という流れに寄せます。

## 5. なぜ別ブランチでやるべきか

この変更は、単なる色替えではありません。

影響範囲が広いです。

- `renderer.py`
- テンプレ選択の考え方
- 固定 pattern とテンプレ layout の関係
- `issueResults` の扱い
- 将来の pattern 追加方法

つまり、**今の安定版を残したまま試す** のが大事です。

## 6. このプロジェクトでおすすめする運用

### ブランチの役割

- `main`
  - いつでも戻れる安定版
- `template-master-migration`
  - `スライドテンプレ.pptx` を基盤にするための作業ブランチ

### 実務的な進め方

1. `main` は安定版として維持する
2. 大きな変更は `template-master-migration` で進める
3. 途中で崩れても `main` は無傷
4. うまくいったら、あとで `main` に反映する

## 7. 戻したくなったらどうするか

### 一番簡単

```powershell
git switch main
```

これで安定版ブランチに戻れます。

### 変更履歴を見たい

```powershell
git log --oneline --decorate --graph --all
```

### 今どのブランチか知りたい

```powershell
git branch
```

## 8. GitHub は使うべきか

結論としては、**使うべき** です。

理由:

- ローカルだけより安全
- あとから履歴を見返しやすい
- 作業分岐の理解がしやすい
- 失敗しても戻しやすい

ただし、今日すぐに必要なのはまず **ローカル Git の開始** です。

GitHub 連携はその次でも大丈夫です。

## 9. この document を読むタイミング

### 今の状態を理解したいとき

- `README.md`
- `docs\architecture.md`
- `docs\git-and-migration-guide.md`

### 大きな変更を始める前

- この `docs\git-and-migration-guide.md`

### 変更方針を思い出したいとき

- `docs\architecture.md`
  - 今の仕組み
- `docs\git-and-migration-guide.md`
  - これからの安全な進め方

