# fika-deck — Claude Code Skill

株式会社FIKA の書式で .pptx 資料を作る Claude Code 用スキル。

- **考え方**: 見た目（色・文字・ロゴ・枠）は固定、中身の並べ方は資料ごとの指示に合わせる
- **書式**: チャコール `#1C1C1C` × オレンジ `#B8602A` × ネイビー `#18213F`、メイリオ
- `SKILL.md` — トリガー条件とワークフロー
- `scripts/brand.js` — デザインシステム（レイアウト定義とヘルパー関数）
- `scripts/build-template.js` — 手作業用テンプレートの生成スクリプト（全ヘルパーの実例）
- `references/design-system.md` — 配色・文字サイズ・ページ構成・ルール
- `assets/` — ロゴ（文字ロゴ／丸いマーク、黒・白）と `FIKA_deckテンプレート.pptx`

## インストール（Windows）

必要なもの：Claude（デスクトップアプリの Code タブ、または Claude Code）、Git、Node.js。
PowerPoint があると、Claude が仕上がりを自分で開いて確認できる（なくても資料は作れる）。

PowerShell で次の2行を順に実行する。

```powershell
git clone https://github.com/kuerban-oss/fika-deck-skill.git "$HOME\.claude\skills\fika-deck"
```

```powershell
npm install --prefix "$HOME\.claude\skills\fika-deck"
```

Claude を開き直すと使える。Claude に「上の2行を実行して」と頼んでもよい。

## 使い方

Claude に「fika-deck skill を使って、〇〇の資料を作って」と頼む。

**skill の名前を必ず言う。** crossborders-deck など他の資料用 skill も入れていると、名前を言わない場合に
そちらの書式で作られることがある。CROSSBORDERS の資料は「crossborders-deck skill を使って」と頼む。

並べ方の希望（「左に地図、右に表」など）が
あればそのまま伝える。指定がなければ Claude が内容に合わせて決める。

Claude を使わずに手作業で作る人は `assets/FIKA_deckテンプレート.pptx` を使う。

## 更新

```powershell
git -C "$HOME\.claude\skills\fika-deck" pull
```

## 直したいとき

書式を変えるのは `scripts/brand.js` と `references/design-system.md`。変えたら
`node scripts/build-template.js` でテンプレートを作り直す。
