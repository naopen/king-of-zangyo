# 年間の列名を「累計年間残業」に変える 作業計画

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** 年間の列名と使い方ページの説明を「目安」から「累計」にそろえ、v2.6.2として提出できる状態にする。

**Architecture:** 文言と画像だけを変える。計算、色分け、保存データには触らない。

**Tech Stack:** Chrome拡張機能（Manifest V3、素のJavaScript）、`node --test`

**Spec:** `docs/superpowers/specs/2026-12-25-annual-cumulative-label-design.md`

## Global Constraints

- 新しい列名は「累計年間残業」。月の「現時点の目安残業」は変えない
- コミットメッセージは `docs/commit-instructions.md` の型で、1行の日本語
- `git push` とストアへの提出は、NaokiのOKを別にもらうまでしない

## Review Focus

- 使い方ページの冒頭の説明文は、1行に収まる幅が668px。長くなって2行に折り返していないか
- 年間の表の見出しが130pxの列の中で折り返していないか
- 撮り直した画像の数字（250:12、2026/10/29 18:30）が、`alt` の文と合っているか

## Task 1: 文言

**Files:** `tests/guide.test.js`、`content.js:1153`、`guide/index.html`

- [ ] `tests/guide.test.js` にテストを足す。`content.js` と使い方ページの両方に「累計年間残業」があり、どちらにも「目安年間残業」「年間の目安残業」「年度の目安残業」が無いことを確かめる
- [ ] `make test` で、足したテストだけが落ちるのを見る
- [ ] `content.js` の列名と、使い方ページの冒頭、1節、3節、画像2枚の `alt` を直す
- [ ] `make test` がすべて通るのを見て、コミットする

## Task 2: 画像

**Files:** `guide/img/shot-annual.png`、`guide/img/shot-annual-unfetched.png`、`store-assets/screenshot.png`

- [ ] `store-assets/guide-shots.html` と `store-assets/screenshot-compose.html` の先頭にある手順で撮る
- [ ] 前の画像と寸法を比べ、目で見て、列名のほかに変わった所が無いのを確かめてコミットする

## Task 3: 仕上げ

**Files:** `manifest.json`、`docs/worklogs/2026-12-25-annual-cumulative-label-v2.6.2.md`

- [ ] `version` を `2.6.2` にする
- [ ] 使い方ページを開いて、Review Focusの3点を見る
- [ ] `work-reviewer` に見せ、指摘を直してからコミットする
- [ ] 作業ログを書いてコミットする
