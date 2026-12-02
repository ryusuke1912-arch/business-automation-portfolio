# 講師紹介カード（A4・PDF）

先生の情報（JSON）と写真から、A4縦1枚の講師紹介カードをPDFで出力します。

## 使い方
1. 写真を `photos/` に置く（jpg / png、正方形に近いものが綺麗。顔が中央に来るように）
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
| year / lead / footer | 年度・リード文・フッター |
| name | 氏名（「先生」は自動で付く） |
| photo | 写真のパス |
| birthday / hometown / club / hobby | 誕生日・出身地・部活・趣味 |
| foods | ベスト食べ物（配列） |
| message | ひとこと |
| subjects | 過去の指導科目 |
| brain_rule_label / brain_rule | 脳科学14か条のラベルと本文 |
| episode | 学習エピソード |

`teachers/` `photos/` `output/` は個人情報を含むため Git 管理外です。
