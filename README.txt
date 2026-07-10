PROJECT100 Ver2 Build019

今回のBuildは見た目・操作・Excel出力を変えず、内部ファイルを整理しています。

ファイル構成
- main.py            起動専用
- ui.py              画面・入力操作
- config.py          担当者、部位、仕様、テンプレート設定
- utils.py           半角変換、金額変換、見積番号など
- excel_helpers.py   Excel結合セル処理など

導入方法
1. PROJECT100フォルダ内の現在の main.py を念のためコピーして保管
2. ZIP内の5ファイルをPROJECT100フォルダへコピー
3. 既存のtemplate.xlsx、favorites.json、price_master.json、outputフォルダは消さない
4. VS Codeのターミナルで実行
   py -3 main.py

注意
- ui.pyなどもmain.pyと同じPROJECT100フォルダに置いてください。
- main.pyだけコピーすると起動しません。
