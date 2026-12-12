UMD Ebook Batch Converter(For windows 10 or 11)

本程式根據linpinger的umd2txt新增更簡單易懂的執行介面，讓不會使用命令提示字元的使用者能更直覺的操作，原始程式的連結：https://github.com/linpinger/umd2txt?tab=readme-ov-file

本程式支援將以前的UMD書檔轉換為mobi、epub、azw3、txt檔案，可一次轉換多個檔案。

注意：因本程式的基礎umd2txt的設計，轉換後的檔案預設是簡體中文，並可能不包括原檔案內的圖片。

本程式支援繁體中文、英文及日文介面。 本程式使用openCC支援繁簡轉換。 如果需要將UMD書檔轉換成txt以外檔案，必須先安裝calibre程式，請至官網安裝：https://calibre-ebook.com/zh_TW/download。

2026/12/12更新：
・內建 UMD 解析器，不再需要 umd2txt；EPUB 直接輸出，保留封面與目錄。
・MOBI／AZW3 改由 EPUB 經 Calibre 轉換，同樣保留封面與目錄。
・簡→繁改用台灣字形（例：为→為、着→著），不轉換用語。
・移除章節開頭重複的章名，自動略過空白的插圖章節。
・修正轉換過程中程式可能當機的問題。
・修正轉換完成後，下拉選單可被任意輸入的問題。
・修正切換介面語言時，繁簡轉換設定被重設的問題。
・修正取消轉換時，處理中的檔案被誤算為「失敗」的問題；取消時也會中斷正在執行的 Calibre。
・同一個檔案不會再被重複加入清單。
・自動尋找 Calibre 的預設安裝位置。
・程式資料夾無法寫入時，暫存檔與紀錄檔改存到其他位置；轉換失敗時會顯示紀錄檔路徑。
・程式圖示已內建於程式中。
・拖曳功能載入失敗時，程式仍可正常開啟。

This program is based on umd2txt by linpinger and adds a simple and intuitive graphical user interface (GUI). This allows users who are not familiar with the command prompt to use the tool easily. Link to the original program: https://github.com/linpinger/umd2txt?tab=readme-ov-file

This program supports converting UMD book files into MOBI, EPUB, AZW3, 和 TXT formats, 和 supports batch conversion of multiple files.

Due to the design of umd2txt, the foundation of this program, the converted file will be in simplified Chinese by default and may not include images from the original file.

The program's interface supports Traditional Chinese, English, 和 Japanese.

This program uses OpenCC to support conversion between Traditional and Simplified Chinese.

Requirement: To convert UMD files to formats other than TXT (e.g., EPUB, MOBI, AZW3), Calibre must be installed. Please download it from the official website: https://calibre-ebook.com/download。

2026/12/12 Update:
- Built-in UMD parser; umd2txt is no longer required. EPUB is generated directly with cover and table of contents.
- MOBI/AZW3 are now converted from EPUB via Calibre, also keeping the cover and table of contents.
- Simplified → Traditional conversion now uses Taiwan character forms (e.g. 为→為, 着→著); vocabulary is not changed.
- Removed duplicated chapter titles at the start of chapters; empty illustration chapters are skipped automatically.
- Fixed a possible crash during conversion.
- Fixed dropdown menus becoming editable after conversion.
- Fixed the Chinese conversion setting being reset when switching the interface language.
- Fixed the file being processed being counted as "failed" when cancelling; cancelling now also stops a running Calibre conversion.
- The same file can no longer be added to the list twice.
- Calibre is now found automatically in its default install location.
- If the program folder is not writable, temporary files and the log are saved elsewhere; the log path is shown when a conversion fails.
- The program icon is now built into the program.
- The program still opens normally if the drag & drop component fails to load.
  

本プログラムは、linpinger氏が開発した「umd2txt」をベースに、よりシンプルで分かりやすい実行インターフェースを追加したものです。これにより、コマンドプロンプトの操作に不慣れな方でも、直感的に操作できます。 オリジナルプログラムのリンク：https://github.com/linpinger/umd2txt?tab=readme-ov-file

本プログラムは、UMD形式の電子書籍ファイルをMOBI、EPUB、AZW3、TXT形式に変換し、複数ファイルの同時変換（バッチ処理）に対応しています。

本プログラムの基盤である umd2txt の設計上、変換後のファイルはデフォルトで簡体字中国語となり、元のファイル内の画像は含まれない可能性があります。

プログラムのインターフェースは、繁体字中国語、英語、日本語に対応しています。

OpenCCを利用して、繁体字と簡体字の相互変換をサポートしています。

必須要件： UMDファイルをTXT以外の形式（例：EPUB、MOBI、AZW3）に変換するには、事前にCalibreをインストールする必要があります。公式サイトからインストールしてください：https://calibre-ebook.com/ja/download。

2026/12/12 更新：
・UMD パーサーを内蔵し、umd2txt が不要になりました。EPUB を直接出力し、表紙と目次を保持します。
・MOBI／AZW3 は EPUB から Calibre で変換するようになり、表紙と目次も保持されます。
・簡体字→繁体字の変換で台湾の字形を使用するようになりました（例：为→為、着→著）。語彙は変換しません。
・章の冒頭で重複していた章タイトルを削除し、空の挿絵章を自動的にスキップするようになりました。
・変換中にプログラムがクラッシュする可能性がある問題を修正しました。
・変換完了後、ドロップダウンメニューに文字を入力できてしまう問題を修正しました。
・インターフェース言語を切り替えると、簡体字・繁体字変換の設定がリセットされる問題を修正しました。
・変換をキャンセルした際、処理中のファイルが「失敗」として数えられる問題を修正しました。キャンセル時は実行中の Calibre も停止します。
・同じファイルがリストに重複して追加されないようになりました。
・Calibre の標準インストール先を自動で検出するようになりました。
・プログラムのフォルダに書き込めない場合、一時ファイルとログを別の場所に保存するようになりました。変換に失敗した場合はログの保存先を表示します。
・プログラムアイコンをプログラムに内蔵しました。
・ドラッグ＆ドロップ機能の読み込みに失敗しても、プログラムが正常に起動するようになりました。
