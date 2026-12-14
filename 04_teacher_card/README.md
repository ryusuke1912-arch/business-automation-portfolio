# 講師紹介カード（A4・PDF）

先生の情報（JSON）と写真から、A4縦1枚の講師紹介カードをPDFで出力します。

## 使い方
1. 写真を `photos/` に置く（縦長3:4に切り抜き、顔が上寄り中央に来るように）
2. `examples/sample.json` をコピーして `teachers/<名前>.json` を作り、内容を書き換える
3. 実行
   ```bash
   node build.js                      # teachers/ の全員分
   node build.js teachers/yamada.json # 1人だけ
   ```
4. `output/<名前>.pdf` を印刷（確認用に `.png` も出力）

文章が長すぎてA4に収まらない場合は警告が出ます。

## 項目
| キー | 内容 |
|---|---|
| year / catch / footer | 年度・キャッチ文・フッター（catch・footerは省略可） |
| name | 氏名（「先生」は自動で付く） |
| photo | 写真のパス |
| birthday / hometown / club / hobby | 誕生日・出身地・部活・趣味 |
| foods | ベスト食べ物（配列） |
| foods_plain | true で順位番号の代わりに「●」表示（順位でない一覧用） |
| brain_rule_en / brain_rule_label | 帯の見出し（例：「MOTTO」「座右の銘\\nモットー」。省略時は脳科学14か条） |
| foods_label / foods_icon | 食べ物欄の見出しとアイコン（例：「ベストお笑い」「🎤」。省略可） |
| message | ひとこと（空なら非表示） |
| subjects | 指導科目（配列。空ならその欄ごと非表示） |
| brain_rule | おすすめ脳科学14か条 |
| episode | 学習エピソード |

`teachers/` `photos/` `output/` は個人情報を含むため Git 管理外です。
