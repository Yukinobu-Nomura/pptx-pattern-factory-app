# Git と大きな改修の進め方

この文書は、`pptx-pattern-factory-app` を安全に育てるための、初心者向け Git ガイドです。

特にこのプロジェクトでは、

- 今の安定版を残したい
- 壊れても戻りたい
- 将来 `スライドテンプレ.pptx` を土台にする大きな改修も進めたい

という前提があるため、**「戻れる状態を保ったまま進める」** ことを重視しています。

## 1. まず結論

このプロジェクトでは、次の考え方で進めるのが安全です。

1. 安定版は `main` に置く
2. 大きな変更は別ブランチで進める
3. 途中で壊れても、まず `main` に戻ればよい
4. うまくいった変更だけをあとで `main` に取り込む

つまり、**「今の良い状態を保存してから実験する」** という運用です。

## 2. 用語をやさしく言うと

### Git

ファイルの履歴を保存する仕組みです。

「どの時点で、何を変えたか」をあとからたどれます。

### commit

セーブポイントです。

ゲームでいう「途中保存」に近いです。

### branch

作業レーンです。

1 本の作業線しかないと、試作で壊した時に安定版まで壊れます。  
そこで、用途ごとにレーンを分けます。

例:

- `main` = 安定版
- `template-master-migration` = 大きな実験用

### GitHub

Git の履歴をクラウドにも置く場所です。

ローカルだけでも動きますが、GitHub に push すると、

- PC が壊れても戻しやすい
- 過去の状態をいつでも取り出せる
- 別ブランチの比較がしやすい

という利点があります。

## 3. このプロジェクトの今の状態

現在はすでに Git 管理を始めています。

主なブランチは次の 2 本です。

- `main`
  - いまの安定版
- `template-master-migration`
  - 今後の大きな改修を試すための作業用ブランチ

現在の安定版は、

- Gemini が `slide_plan JSON` を作る
- Python が validation する
- Python が PPTX を描く

という構成で動いています。

詳細は `docs\architecture.md` を参照してください。

## 4. ブランチとは何か

### イメージ

ブランチは「作業の分岐」です。

たとえば、

1. `main` で安定して動いている
2. でも新しいことを試したい
3. そのまま試すと、安定版まで壊れるかもしれない

このとき、別ブランチを切ると、

- `main` はそのまま安全に残る
- 実験は別レーンで進められる

という状態になります。

### このプロジェクトでの意味

このプロジェクトでは、将来

- `スライドテンプレ.pptx` の slide master を使う
- slide layouts をそのまま使う
- theme や media も引き継ぐ

という中〜大規模変更をしたいので、**ブランチ分離が特に重要** です。

## 4.5 フォルダをコピーしない理由

今回の正式方針は、**`pptx-pattern-factory-app-second` のようにフォルダを複製しない** ことです。

代わりに、

- `main` に今の安定版を残す
- `template-master-migration` で大きな改修を進める

という進め方にします。

### なぜフォルダコピーではなくブランチなのか

フォルダを複製すると、一見わかりやすそうですが、あとで次の問題が起きやすいです。

- 同じ修正を2つのフォルダへ入れる必要が出る
- どちらが新しいのか分かりにくくなる
- 差分比較が難しくなる
- 片方だけ修正漏れしやすい

一方でブランチなら、

- 中身は1つのプロジェクトのまま
- 何を変えたか Git で比較しやすい
- うまくいかなければ `main` に戻れる
- うまくいった部分だけ `main` に取り込みやすい

という利点があります。

### 今回の実務ルール

今後は次のように考えると分かりやすいです。

1. 普段見る基準は `main`
2. `スライドテンプレ.pptx` を土台にする大改修は `template-master-migration`
3. フォルダを増やすのではなく、Git の branch を増やして管理する

つまり、**「別アプリを作る」のではなく、「同じアプリを安全に進化させる」** という方針です。

## 5. 壊れた時の戻し方

「戻す」といっても、実は状況がいくつかあります。  
状況別に考えるのが大事です。

### ケース A. とにかく安定版に戻りたい

一番簡単なのはこれです。

```powershell
git switch main
```

これで `main` ブランチに戻れます。

### ケース B. いまの作業は残したまま、いったん離れたい

変更を捨てたくない場合は、先に commit します。

```powershell
git status
git add .
git commit -m "WIP: save current work before switching"
git switch main
```

これで「今の途中状態」を保存してから `main` に戻れます。

### ケース C. 直前の commit の内容だけ取り消したい

初心者向けに安全なのは `revert` です。

```powershell
git log --oneline
git revert <commit-id>
```

これは「履歴を壊さずに、打ち消す commit を追加する」動きです。

### ケース D. どこが壊れたか比較したい

```powershell
git diff main..template-master-migration
```

または現在の差分を見るなら:

```powershell
git status
git diff
```

### 最初のうちは避けた方がいい操作

以下は強力ですが、慣れるまでは不用意に使わない方が安全です。

```powershell
git reset --hard
git checkout -- .
```

これらは**未保存の変更を消す** ことがあるためです。

## 6. まず覚えると便利なコマンド

### 今どのブランチにいるか知りたい

```powershell
git branch
```

### 今の変更状況を知りたい

```powershell
git status
```

### 履歴をざっくり見たい

```powershell
git log --oneline --decorate --graph --all
```

### ブランチを切り替えたい

```powershell
git switch main
git switch template-master-migration
```

### 変更を保存したい

```powershell
git add .
git commit -m "Describe what changed"
```

### GitHub に送りたい

```powershell
git push
```

### GitHub から最新を取りたい

```powershell
git pull
```

## 7. おすすめの日常運用

このプロジェクトでは、次の流れがおすすめです。

### 安定作業をするとき

```powershell
git switch main
git pull
git status
```

### 大きな変更を始めるとき

```powershell
git switch template-master-migration
git pull
git status
```

### 変更を一区切りつけたとき

```powershell
git add .
git commit -m "Explain the change briefly"
git push
```

ポイントは、**壊れてから戻すより、区切りごとに commit しておく方が楽** だということです。

## 8. このプロジェクトでの実務的な使い分け

### `main`

- いま動く状態を保つ場所
- まずここに戻れば安心
- 日常的な確認先

### `template-master-migration`

- 大きめの改修を進める場所
- 失敗しても `main` は守られる
- slide master / layout ベースへの移行検証に向いている

## 9. これから予定している大きな変更

今後やりたいのは、出力される PPTX 全体が `スライドテンプレ.pptx` の

- slide master
- slide layouts
- theme
- media

を持つ形へ寄せることです。

これは可能ですが、現状の

```python
prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
```

という「空の PPTX から描く」方式から、

```python
prs = Presentation("assets/templates/スライドテンプレ.pptx")
```

のような「テンプレートを土台にする」方式へ、考え方を大きく変える必要があります。

だからこそ、別ブランチで進める意味があります。

## 10. 困った時のおすすめ手順

迷ったら、次の順で確認すると整理しやすいです。

1. `git status`
2. `git branch`
3. `git log --oneline --decorate --graph --all`
4. 必要なら `git switch main`

つまり、

- 何が変わっているか
- どのブランチにいるか
- どこまで保存されているか

を先に見る、ということです。

## 11. この文書と一緒に読むとよい資料

### 入口として読む

- `README.md`

### 中の仕組みを知る

- `docs\architecture.md`

### Git と戻し方を知る

- この `docs\git-and-migration-guide.md`

## 12. まずはこの理解で十分

最初の段階では、次の 3 つだけ覚えれば十分です。

1. `main` は安定版
2. 大きい作業は別ブランチでやる
3. 困ったら `git status` を見て、必要なら `git switch main` に戻る

これだけでも、かなり安心して作業を進められます。
