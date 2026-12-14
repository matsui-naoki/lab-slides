# lab-slides

材料・化学系の研究発表スライド（.pptx）を作る Claude 用スキルです。
見出しは「やったこと」、図を並べて、解釈は図の下に 1–2 行、という研究室の型で作ります。

## 入れ方

Claude Code（ターミナル、デスクトップアプリ）では、次の 2 行です。

```bash
git clone https://github.com/matsui-naoki/lab-slides.git ~/.claude/skills/lab-slides
pip install python-pptx pillow
```

新しい版にするとき：

```bash
git -C ~/.claude/skills/lab-slides pull
```

画像での確認には LibreOffice、poppler、ImageMagick を使います。

## 使い方の例

- 「このフォルダのデータで研究室ミーティングのスライドを作って。背景は Slack と論文を調べて」
- 「学会用に 12 分で。実験条件も 1 枚」
- 「データ集なので背景はいらない」

背景の調べものには、自分の Claude に Slack やメールがつながっている必要があります。つながっていなければ、手元の資料と論文だけで作り、見られなかったものを伝えます。検索に出るのは、自分が見られるチャンネルとメールだけです。
外に出す前に、未発表データ、共同研究先の情報、機密の印がある資料の値が入っていないかを自分で確認してください。

## もとにしたもの

Gabberflast さんの [academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill)（MIT License）を改変したものです。

- 受け継いだ点：1 枚で言うことは 1 つ、要点を図に直接書く、要点だけを通して読んで筋を確かめる、最後は結論で終える、補足スライドで質問に備える
- 足した点：Slack、メール、過去の資料、論文を調べて、背景・目的・実験条件のスライドを組み立てる手順
- 変えた点：見出しを結論の文から「やったこと」にし、結論を図の下へ移した。図を 1–3 枚並べる。紺の背景をやめて白地に黒。日本語の言い回しと材料系の図の説明の型を追加。部品を python-pptx で書き直した

## ライセンス

MIT License。`LICENSE` に元の著作権表示を残しています。
