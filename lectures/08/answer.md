# 第8回 解答

## 演習

<!-- 終わらなかった STEP は、空欄のままでかまいません。 -->

### 判定結果

- STEP 1: 合格
- STEP 2: 不合格
  - 退行ケースのうち 3 件が不合格
- STEP 3: 合格

### STEP 2で不合格になった原因

- **run の比較**
  - `pass_rate`、`citation_rate`、`expected_lecture_rate` は、合格した場合は `1`、不合格だった場合は `0` になった。
- **トレースから分かったこと**
  - STEP 1 の回答には、出典（第N回）とページ番号が記載されていた。
  - STEP 2 の回答では、出典とページ番号が記載されていなかった。

### 気づき・疑問

合格か不合格かで各レートが `1` または `0` の極端な値になる仕組みが気になった。部分点の出し方や評価基準の作り方についても、疑問がある。

## 宿題

<!-- 基礎・実装・発展のどれか1つに取り組めば完了です。 -->

- **取り組んだレベル:** 実装
- **やったこと:** 出典に書かれたページが検索結果に含まれているかを照合し、照合できた割合の表示機能と、照合できない箇所のログ出力機能を実装した。
- **結果:** 実装したルールとゲートの実行を確認した。

### 確認ケース

#### ケース 1: p.99を検索して照合できなかった場合

```bash
uv run python -c "from app.gate import check_answer; print(check_answer('固定します（第2回・PDF p.99）', ['search_materials'], [], 2, {(2, 52)}))"
```

```text
{'citation': True, 'searched': True, 'no_search_error': True, 'expected_lecture': True, 'cited_pages_retrieved': False}
```

#### ケース 2: p.52を検索して照合できた場合

```bash
uv run python -c "from app.gate import check_answer; print(check_answer('固定します（第2回・PDF p.52）', ['search_materials'], [], 2, {(2, 52)}))"
```

```text
{'citation': True, 'searched': True, 'no_search_error': True, 'expected_lecture': True, 'cited_pages_retrieved': True}
```

### 気づき・疑問

出典ページを検索結果と照合することで、回答に資料にないページ番号が含まれるケースを機械的に検出できることが分かった。
