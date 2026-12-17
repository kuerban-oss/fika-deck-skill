---
name: fika-deck
description: Generate .pptx presentations in the FIKA house style (charcoal #1C1C1C / burnt orange #B8602A / navy #18213F, Meiryo, Fika logo, conclusion-style titles). Use whenever the user asks for a PPT, deck, スライド, 資料, 提案資料, 検討材料, 事業計画書 or 報告資料 for 株式会社FIKA, UNPLAN, Yamaai crew, or a FIKA project (新規拠点, ホステル計画 など), or says "FIKA のフォーマットで" / "FIKA deck". For CROSSBORDERS-branded material use the crossborders-deck skill instead.
---

# FIKA Deck

Build FIKA decks with Node + pptxgenjs on top of `scripts/brand.js`. The point of this skill is
that decks made by different people look like they came from the same company.

**Two layers — keep them apart:**

- **Style is fixed.** Colors, font, logo, and the frame (section number, title, source line,
  footer, page number) come from `brand.js` and are never changed per deck.
- **Layout is the user's.** How the content is arranged inside the body area follows the
  user's instructions for that deck. The pattern helpers (`cards`, `table`, `stats`, `steps`)
  are reference examples, not rules — use one only when the user gave no instruction that fits
  better, and never force content into three boxes because a helper exists.

## Workflow

1. **Content first.** Collect the real content (numbers, names, dates, sources) from the user,
   the conversation, or their files. Never invent figures — write 〈要確認〉 for anything
   unknown. Plan the slide list before writing code: one message per slide.
2. **Layout: follow the instructions, then ask, then decide.** If the user said how a slide
   should be arranged (「左に地図、右に表」「4つ並べて」「写真を大きく」), build exactly that
   inside the body area. If they gave no instruction for a slide, pick the arrangement that
   fits the content and say which one you picked. Ask only when the choice changes what the
   slide says.
3. **Read `references/design-system.md`** for the palette, type sizes, page anatomy and the
   hard rules. `scripts/build-template.js` is the worked example of every helper.
4. **Write the deck script** in a working folder:

   ```js
   // SKILL_DIR = this skill's base directory (shown when the skill loads), with forward slashes
   const B = require("<SKILL_DIR>/scripts/brand.js");
   (async () => {
     const p = B.newDeck({ title: "新規拠点 市場調査" });
     B.cover(p, { kicker: "新規拠点PJ｜市場調査", title: "…", subtitle: "…", meta: "2026年12月17日　定例MTG／作成者" });
     const s = B.slide(p, { no: "01", section: "立地", title: "駅から徒歩4分、周辺は小規模な宿が中心", source: "出典：…" });
     // 本文は B.AREA（lead ありなら B.AREA_LEAD）の中に、指示どおりに配置する
     B.text(s, "…", { x: B.AREA.x, y: B.AREA.y, w: 6, h: 1, fontSize: 14 });
     B.closing(p, { lead: "次のアクション：…", meta: "株式会社FIKA　担当：…" });
     await B.save(p, "out.pptx");          // 必ず B.save（p.writeFile を直接呼ばない）
   })();
   ```

   Replace `<SKILL_DIR>` with the absolute path of this skill's folder (the "Base directory"
   reported when the skill loads, e.g. `C:/Users/<name>/.claude/skills/fika-deck`). Run the
   script with `node`. If `require` fails on pptxgenjs/jszip, run `npm install` once in that
   folder.
5. **Always finish with `B.save()`.** It writes the file and then fixes what pptxgenjs cannot
   do: FIKA colors and Meiryo in the theme, Japanese font hints (`lang="ja-JP"`, no
   Simplified-Chinese charset), a real picture placeholder, and page numbers that survive when
   a colleague adds slides in PowerPoint. A deck written with `p.writeFile()` has the stock
   Office palette and may show kanji in a Chinese font.
6. **Titles are conclusions.** 「市場調査」ではなく「駅のまわりは小規模な宿が中心」. One
   sentence, 24pt, two lines at most. Put the section name in `section`, not in the title.
7. **Verify before delivering.** Export to PDF with PowerPoint and LOOK at every slide:
   nothing overflows or overlaps, orange is scarce, titles sit at the same place, source lines
   are filled or blank (never the prompt text).

   ```powershell
   $pp = New-Object -ComObject PowerPoint.Application
   $deck = $pp.Presentations.Open("C:\full\path\out.pptx", $true, $false, $false)
   $deck.SaveAs("C:\full\path\out.pdf", 32); $deck.Close(); $pp.Quit()
   ```

   If PowerPoint is unavailable, deliver the .pptx and say it was not checked visually.
8. **Deliver the .pptx** (plus the PDF preview). File name: `YYYYMMDD_案件_内容.pptx`.

## Slide plan defaults

Cover → content slides → closing. Add `B.section()` dividers only past ~10 slides. Every
content slide has section number, title and page number; add a source line whenever the slide
shows a number, a quote or a photo. 3–8 slides unless asked otherwise.

## For people, not scripts

`assets/FIKA_deckテンプレート.pptx` is the same design as a normal PowerPoint template (8
layouts, theme colors, a rules page). Give that file to a colleague who wants to build a deck
by hand; rebuild it with `node scripts/build-template.js` after changing `brand.js`.
