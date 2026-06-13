import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ===== スタイル定義 =====
def header_style(cell, color="1F4E79"):
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="FFFFFF")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

def subheader_style(cell, color="2E75B6"):
    cell.font = Font(bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="CCCCCC")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

def category_style(cell, color="D6E4F0"):
    cell.font = Font(bold=True, color="1F4E79", size=10)
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    thin = Side(style="thin", color="CCCCCC")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

def data_style(cell, even=False):
    cell.font = Font(size=10)
    cell.fill = PatternFill("solid", fgColor="F5F9FF" if even else "FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="DDDDDD")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

def code_style(cell, even=False):
    cell.font = Font(name="Courier New", size=10, color="C0392B")
    cell.fill = PatternFill("solid", fgColor="F5F9FF" if even else "FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="DDDDDD")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


# ===================================================
# シート1: スラッシュコマンド
# ===================================================
ws1 = wb.active
ws1.title = "スラッシュコマンド"

slash_data = [
    # (カテゴリ, コマンド, 説明)
    ("セッション管理", "/clear / /reset / /new", "新しい会話を開始。以前の会話は /resume で参照可能"),
    ("セッション管理", "/resume [session] / /continue", "会話IDまたは名前で以前のセッションを再開"),
    ("セッション管理", "/branch [name]", "現在の会話の分岐を作成し、別の方向を試す"),
    ("セッション管理", "/rewind / /checkpoint / /undo", "会話やコードを以前の状態に巻き戻す"),
    ("セッション管理", "/rename [name]", "現在のセッションに名前を付ける"),
    ("セッション管理", "/background [prompt] / /bg", "セッションをバックグラウンドエージェントとして切り離す"),
    ("セッション管理", "/stop", "バックグラウンドセッションを停止"),
    ("セッション管理", "/exit / /quit", "Claude Code を終了"),
    ("セッション管理", "/compact [instructions]", "会話を要約してコンテキストを節約"),
    ("セッション管理", "/fork <directive>", "フォークされたサブエージェントを生成"),
    ("情報・ヘルプ", "/help", "ヘルプと利用可能なコマンドを表示"),
    ("情報・ヘルプ", "/status", "バージョン、モデル、アカウント、接続状態を表示"),
    ("情報・ヘルプ", "/usage / /cost / /stats", "セッションコスト、利用制限、活動統計を表示"),
    ("情報・ヘルプ", "/context [all]", "現在のコンテキスト使用量をグリッドで可視化"),
    ("情報・ヘルプ", "/release-notes", "変更履歴をインタラクティブに確認"),
    ("情報・ヘルプ", "/insights", "Claude Code セッションの分析レポートを生成"),
    ("情報・ヘルプ", "/recap", "現在のセッションの一行サマリーを生成"),
    ("情報・ヘルプ", "/debug [description]", "デバッグログを有効化してトラブルシュート"),
    ("情報・ヘルプ", "/doctor", "Claude Code のインストールと設定を診断"),
    ("コード・開発支援", "/code-review [low|medium|high|max|ultra] [--fix] [--comment]", "コードの差分をレビュー。--fix で修正適用、--comment で PR コメント投稿"),
    ("コード・開発支援", "/simplify [target]", "変更コードのリファクタリング・最適化提案と適用"),
    ("コード・開発支援", "/security-review", "現在のブランチの変更をセキュリティ脆弱性の観点でレビュー"),
    ("コード・開発支援", "/review [PR]", "プルリクエストをローカルでレビュー"),
    ("コード・開発支援", "/diff", "インタラクティブな差分ビューアーを開く"),
    ("コード・開発支援", "/batch <instruction>", "コードベース全体への大規模な変更を並列オーケストレーション"),
    ("コード・開発支援", "/run", "プロジェクトのアプリを起動して変更を確認"),
    ("コード・開発支援", "/verify", "コードの変更が意図通りに動作するか確認"),
    ("コード・開発支援", "/ultrareview [PR]", "クラウドサンドボックスでの詳細な多エージェントコードレビュー"),
    ("コード・開発支援", "/ultraplan <prompt>", "ウルトラプランセッションで計画を立案・実行"),
    ("プロジェクト設定", "/init", "プロジェクトに CLAUDE.md ガイドを初期化"),
    ("プロジェクト設定", "/config / /settings", "テーマ、モデル、出力スタイルなどの設定画面を開く"),
    ("プロジェクト設定", "/memory", "CLAUDE.md メモリファイルを編集・管理"),
    ("プロジェクト設定", "/permissions / /allowed-tools", "ツールの許可・拒否ルールを管理"),
    ("プロジェクト設定", "/hooks", "ツールイベントのフック設定を表示"),
    ("プロジェクト設定", "/mcp [reconnect|enable|disable]", "MCP サーバー接続と認証を管理"),
    ("モデル・モード設定", "/model [model]", "AI モデルを切り替えてデフォルトとして保存"),
    ("モデル・モード設定", "/effort [level|auto]", "モデルの思考量レベルを設定（low / medium / high / max など）"),
    ("モデル・モード設定", "/fast [on|off]", "ファストモードのオン/オフを切り替え"),
    ("モデル・モード設定", "/plan [description]", "プランモードに切り替え"),
    ("モデル・モード設定", "/advisor [model|off]", "アドバイザーツールの有効化/無効化"),
    ("モデル・モード設定", "/voice [hold|tap|off]", "音声入力の切り替え"),
    ("エージェント・バックグラウンド", "/agents", "エージェント設定の管理と並列バックグラウンドセッションの監視"),
    ("エージェント・バックグラウンド", "/tasks / /bashes", "バックグラウンドで実行中の全タスクを表示・管理"),
    ("エージェント・バックグラウンド", "/workflows", "ワークフローの進捗ビューを開く"),
    ("エージェント・バックグラウンド", "/goal [condition|clear]", "ゴールを設定し、条件が満たされるまで作業を継続"),
    ("エージェント・バックグラウンド", "/autofix-pr [prompt]", "CI 失敗やレビューコメントを監視して自動修正するセッションを生成"),
    ("エージェント・バックグラウンド", "/schedule [description] / /routines", "クラウドインフラで定期実行するルーティンを管理"),
    ("エージェント・バックグラウンド", "/loop [interval] [prompt] / /proactive", "プロンプトを繰り返し実行"),
    ("エージェント・バックグラウンド", "/deep-research <question>", "Web 検索を並列展開し、引用付きレポートを生成"),
    ("表示・UI", "/theme", "カラーテーマを変更"),
    ("表示・UI", "/color [color|default]", "現在セッションのプロンプトバーカラーを設定"),
    ("表示・UI", "/tui [default|fullscreen]", "ターミナル UI レンダラーを設定"),
    ("表示・UI", "/focus", "フォーカスビューの切り替え（最後のプロンプトと結果のみ表示）"),
    ("表示・UI", "/copy [N]", "最後のアシスタント応答をクリップボードにコピー"),
    ("連携・外部サービス", "/install-github-app", "Claude GitHub Actions アプリのセットアップ"),
    ("連携・外部サービス", "/install-slack-app", "Claude Slack アプリのインストール"),
    ("連携・外部サービス", "/web-setup", "Claude Code on the Web に GitHub アカウントを接続"),
    ("連携・外部サービス", "/desktop / /app", "Claude Code Desktop アプリにセッションを移動"),
    ("連携・外部サービス", "/teleport / /tp", "Web セッションをこのターミナルに引き込む"),
    ("連携・外部サービス", "/remote-control / /rc", "このセッションをリモートコントロール可能にする"),
    ("連携・外部サービス", "/ide", "IDE 連携の管理と状態表示"),
    ("アカウント・認証", "/login", "Anthropic アカウントにサインイン"),
    ("アカウント・認証", "/logout", "Anthropic アカウントからサインアウト"),
    ("アカウント・認証", "/upgrade", "上位プランへのアップグレードページを開く"),
    ("アカウント・認証", "/usage-credits", "利用クレジットの設定"),
    ("アカウント・認証", "/privacy-settings", "プライバシー設定の表示・更新（Pro/Max のみ）"),
    ("アカウント・認証", "/feedback / /bug / /share", "フィードバック送信・バグ報告"),
    ("その他", "/add-dir <path>", "現在のセッションに作業ディレクトリを追加"),
    ("その他", "/cd <path>", "セッションの作業ディレクトリを変更"),
    ("その他", "/export [filename]", "現在の会話をテキストとしてエクスポート"),
    ("その他", "/skills", "利用可能なスキルの一覧表示"),
    ("その他", "/plugin [subcommand]", "Claude Code プラグインの管理"),
    ("その他", "/keybindings", "キーボードショートカットファイルを編集"),
    ("その他", "/statusline", "ステータスラインの設定"),
    ("その他", "/terminal-setup", "ターミナルキーバインドの設定"),
    ("その他", "/heapdump", "メモリ使用量診断用のヒープスナップショットを出力"),
    ("その他", "/btw <question>", "会話履歴に残さずサイドクエスチョンを質問"),
]

# タイトル行
ws1.merge_cells("A1:C1")
title = ws1["A1"]
title.value = "Claude Code スラッシュコマンド一覧"
title.font = Font(bold=True, color="FFFFFF", size=14)
title.fill = PatternFill("solid", fgColor="1F4E79")
title.alignment = Alignment(horizontal="center", vertical="center")
ws1.row_dimensions[1].height = 30

# ヘッダー行
headers = ["カテゴリ", "コマンド", "説明"]
for col, h in enumerate(headers, 1):
    cell = ws1.cell(row=2, column=col, value=h)
    header_style(cell)
ws1.row_dimensions[2].height = 22

# データ行
row = 3
prev_cat = None
for i, (cat, cmd, desc) in enumerate(slash_data):
    even = (i % 2 == 0)
    cat_cell = ws1.cell(row=row, column=1, value=cat if cat != prev_cat else "")
    cmd_cell = ws1.cell(row=row, column=2, value=cmd)
    desc_cell = ws1.cell(row=row, column=3, value=desc)
    if cat != prev_cat:
        category_style(cat_cell)
        prev_cat = cat
    else:
        data_style(cat_cell, even)
    code_style(cmd_cell, even)
    data_style(desc_cell, even)
    ws1.row_dimensions[row].height = 18
    row += 1

ws1.column_dimensions["A"].width = 22
ws1.column_dimensions["B"].width = 45
ws1.column_dimensions["C"].width = 55
ws1.freeze_panes = "A3"


# ===================================================
# シート2: キーボードショートカット
# ===================================================
ws2 = wb.create_sheet("キーボードショートカット")

shortcut_data = [
    ("基本操作", "Ctrl+C", "実行中の処理を中断、または入力をクリア"),
    ("基本操作", "Ctrl+D", "Claude Code セッションを終了"),
    ("基本操作", "Esc", "Claude の応答を中断（途中の作業は保持）"),
    ("基本操作", "Esc + Esc", "入力の下書きをクリア、または巻き戻しメニューを開く"),
    ("基本操作", "Ctrl+G / Ctrl+X Ctrl+E", "デフォルトテキストエディタで入力を編集"),
    ("基本操作", "Ctrl+L", "画面を再描画（入力と履歴は保持）"),
    ("基本操作", "Ctrl+R", "コマンド履歴の逆方向検索"),
    ("基本操作", "Ctrl+X Ctrl+K", "セッション内のすべてのバックグラウンドサブエージェントを停止"),
    ("表示・ナビゲーション", "Ctrl+O", "トランスクリプトビューアーの切り替え（ツール実行詳細を表示）"),
    ("表示・ナビゲーション", "Ctrl+T", "タスクリストの切り替え"),
    ("表示・ナビゲーション", "Ctrl+B", "実行中のタスクをバックグラウンド化"),
    ("表示・ナビゲーション", "Left/Right arrows", "ダイアログのタブを切り替え"),
    ("表示・ナビゲーション", "Up/Down arrows / Ctrl+P/Ctrl+N", "カーソル移動またはコマンド履歴のナビゲーション"),
    ("モデル・モード切替", "Shift+Tab / Alt+M", "パーミッションモードをサイクル（default → acceptEdits → plan → ...）"),
    ("モデル・モード切替", "Option+P (Mac) / Alt+P", "入力を消さずにモデルを切り替え"),
    ("モデル・モード切替", "Option+T (Mac) / Alt+T", "拡張思考モードのオン/オフ"),
    ("モデル・モード切替", "Option+O (Mac) / Alt+O", "ファストモードのオン/オフ"),
    ("クリップボード", "Ctrl+V / Cmd+V (iTerm2) / Alt+V (Win/WSL)", "クリップボードから画像を貼り付け"),
    ("テキスト編集", "Ctrl+A", "行頭にカーソルを移動"),
    ("テキスト編集", "Ctrl+E", "行末にカーソルを移動"),
    ("テキスト編集", "Ctrl+K", "カーソルから行末までを削除（削除テキストを保存）"),
    ("テキスト編集", "Ctrl+U", "カーソルから行頭までを削除"),
    ("テキスト編集", "Ctrl+W", "前の単語を削除"),
    ("テキスト編集", "Ctrl+Y", "削除したテキストを貼り付け"),
    ("テキスト編集", "Alt+Y", "貼り付け後、削除履歴をサイクル"),
    ("テキスト編集", "Alt+B", "1単語後退"),
    ("テキスト編集", "Alt+F", "1単語前進"),
    ("複数行入力", "\\ + Enter", "改行（全ターミナル対応）"),
    ("複数行入力", "Option+Enter (Mac)", "改行"),
    ("複数行入力", "Shift+Enter", "改行（iTerm2, WezTerm, Ghostty, Kitty, Warp など）"),
    ("複数行入力", "Ctrl+J", "改行（設定不要で全ターミナル対応）"),
    ("特殊入力プレフィックス", "/", "スラッシュコマンド・スキルを起動"),
    ("特殊入力プレフィックス", "!", "シェルコマンドを直接実行し、出力をセッションに追加"),
    ("特殊入力プレフィックス", "@", "ファイルパスのオートコンプリートをトリガー"),
    ("トランスクリプトビューアー内", "?", "キーボードショートカットヘルプを切り替え"),
    ("トランスクリプトビューアー内", "{ / }", "前/次のユーザープロンプトにジャンプ"),
    ("トランスクリプトビューアー内", "Ctrl+E", "すべてのコンテンツを表示切替"),
    ("トランスクリプトビューアー内", "[", "会話全体をターミナルのスクロールバックに出力"),
    ("トランスクリプトビューアー内", "v", "会話を一時ファイルに書き出してエディタで開く"),
    ("トランスクリプトビューアー内", "q / Ctrl+C / Esc", "トランスクリプトビューを閉じる"),
    ("Vim モード - モード切替", "Esc", "INSERT → NORMAL モードへ"),
    ("Vim モード - モード切替", "i / I", "カーソル前 / 行頭に INSERT"),
    ("Vim モード - モード切替", "a / A", "カーソル後 / 行末に INSERT"),
    ("Vim モード - モード切替", "o / O", "下 / 上に新しい行を開いて INSERT"),
    ("Vim モード - モード切替", "v / V", "文字 / 行単位の VISUAL モード開始"),
    ("Vim モード - ナビゲーション", "h/j/k/l", "左/下/上/右に移動"),
    ("Vim モード - ナビゲーション", "w / e / b", "次の単語 / 単語末尾 / 前の単語"),
    ("Vim モード - ナビゲーション", "0 / $", "行頭 / 行末"),
    ("Vim モード - ナビゲーション", "gg / G", "入力の先頭 / 末尾"),
    ("Vim モード - ナビゲーション", "f{char} / F{char}", "文字への前進/後退ジャンプ"),
    ("Vim モード - 編集", "x", "文字を削除"),
    ("Vim モード - 編集", "dd / D", "行を削除 / 行末まで削除"),
    ("Vim モード - 編集", "dw/de/db", "単語/末尾/後退方向に削除"),
    ("Vim モード - 編集", "cc / C", "行を変更 / 行末まで変更"),
    ("Vim モード - 編集", "yy/Y", "行をヤンク（コピー）"),
    ("Vim モード - 編集", "p / P", "カーソル後 / 前にペースト"),
    ("Vim モード - 編集", "u", "アンドゥ"),
    ("Vim モード - 編集", ". (ドット)", "最後の変更を繰り返す"),
    ("Vim モード - 編集", ">> / <<", "インデント / アンインデント"),
    ("Vim モード - テキストオブジェクト", "iw/aw", "単語の内側 / 周囲"),
    ("Vim モード - テキストオブジェクト", 'i"/a"', "ダブルクォートの内側 / 周囲"),
    ("Vim モード - テキストオブジェクト", "i'/a'", "シングルクォートの内側 / 周囲"),
    ("Vim モード - テキストオブジェクト", "i(/a(", "括弧の内側 / 周囲"),
    ("Vim モード - テキストオブジェクト", "i[/a[", "ブラケットの内側 / 周囲"),
    ("Vim モード - テキストオブジェクト", "i{/a{", "ブレースの内側 / 周囲"),
]

ws2.merge_cells("A1:C1")
title2 = ws2["A1"]
title2.value = "Claude Code キーボードショートカット一覧"
title2.font = Font(bold=True, color="FFFFFF", size=14)
title2.fill = PatternFill("solid", fgColor="1F4E79")
title2.alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 30

headers2 = ["カテゴリ", "ショートカット", "説明"]
for col, h in enumerate(headers2, 1):
    cell = ws2.cell(row=2, column=col, value=h)
    header_style(cell)
ws2.row_dimensions[2].height = 22

row = 3
prev_cat = None
for i, (cat, shortcut, desc) in enumerate(shortcut_data):
    even = (i % 2 == 0)
    cat_cell = ws2.cell(row=row, column=1, value=cat if cat != prev_cat else "")
    sc_cell = ws2.cell(row=row, column=2, value=shortcut)
    desc_cell = ws2.cell(row=row, column=3, value=desc)
    if cat != prev_cat:
        category_style(cat_cell)
        prev_cat = cat
    else:
        data_style(cat_cell, even)
    code_style(sc_cell, even)
    data_style(desc_cell, even)
    ws2.row_dimensions[row].height = 18
    row += 1

ws2.column_dimensions["A"].width = 28
ws2.column_dimensions["B"].width = 40
ws2.column_dimensions["C"].width = 52
ws2.freeze_panes = "A3"


# ===================================================
# シート3: CLIフラグ
# ===================================================
ws3 = wb.create_sheet("CLIフラグ・オプション")

cli_data = [
    ("基本コマンド", "claude", "インタラクティブセッションを開始"),
    ("基本コマンド", 'claude "query"', "初期プロンプト付きでセッションを開始"),
    ("基本コマンド", 'claude -p "query"', "プリントモードでクエリを実行して終了"),
    ("基本コマンド", 'cat file | claude -p "query"', "パイプ入力を処理"),
    ("基本コマンド", "claude -c", "現在のディレクトリの最新会話を継続"),
    ("基本コマンド", 'claude -r "<session>" "query"', "セッション ID または名前で再開"),
    ("基本コマンド", "claude update", "最新バージョンに更新"),
    ("基本コマンド", "claude auth login", "Anthropic アカウントにサインイン"),
    ("基本コマンド", "claude auth logout", "サインアウト"),
    ("基本コマンド", "claude auth status", "認証ステータスを JSON で表示"),
    ("基本コマンド", "claude agents", "エージェントビューを開く"),
    ("基本コマンド", "claude attach <id>", "バックグラウンドセッションにアタッチ"),
    ("基本コマンド", "claude logs <id>", "バックグラウンドセッションの最新出力を表示"),
    ("基本コマンド", "claude mcp", "MCP サーバーを設定"),
    ("基本コマンド", "claude stop <id>", "バックグラウンドセッションを停止"),
    ("基本コマンド", "claude ultrareview [target]", "非インタラクティブで ultrareview を実行"),
    ("よく使うフラグ", "--print / -p", "インタラクティブモードなしで応答を出力"),
    ("よく使うフラグ", "--continue / -c", "現在のディレクトリの最新会話を読み込む"),
    ("よく使うフラグ", "--resume / -r", "セッション ID または名前で特定のセッションを再開"),
    ("よく使うフラグ", "--model", "セッションのモデルを設定（sonnet, opus, haiku, fable など）"),
    ("よく使うフラグ", "--output-format", "出力フォーマット指定（text, json, stream-json）"),
    ("よく使うフラグ", "--verbose", "詳細ログを有効化"),
    ("よく使うフラグ", "--debug [category]", "デバッグモードを有効化"),
    ("よく使うフラグ", "--version / -v", "バージョンを表示"),
    ("よく使うフラグ", "--name / -n", "セッションに表示名を設定"),
    ("よく使うフラグ", "--bg", "バックグラウンドエージェントとしてセッションを開始"),
    ("よく使うフラグ", "--worktree / -w", "分離された git ワークツリーで Claude を起動"),
    ("権限・セキュリティ", "--permission-mode", "権限モードを指定（default, acceptEdits, plan, auto, bypassPermissions）"),
    ("権限・セキュリティ", "--dangerously-skip-permissions", "権限プロンプトをスキップ（自動化環境での使用）"),
    ("権限・セキュリティ", "--allow-dangerously-skip-permissions", "bypassPermissions を Shift+Tab サイクルに追加"),
    ("権限・セキュリティ", "--allowedTools / --allowed-tools", "許可ツールをプロンプトなしで実行"),
    ("権限・セキュリティ", "--disallowedTools / --disallowed-tools", "ツールの拒否ルール"),
    ("権限・セキュリティ", "--tools", "使用できる組み込みツールを制限"),
    ("システムプロンプト", "--system-prompt", "デフォルトのシステムプロンプト全体を置換"),
    ("システムプロンプト", "--system-prompt-file", "ファイルからシステムプロンプトを読み込んで置換"),
    ("システムプロンプト", "--append-system-prompt", "デフォルトのシステムプロンプトにテキストを追加"),
    ("システムプロンプト", "--append-system-prompt-file", "ファイルの内容をシステムプロンプトに追加"),
    ("出力・フォーマット", "--output-format", "出力フォーマット（text, json, stream-json）"),
    ("出力・フォーマット", "--input-format", "入力フォーマット（text, stream-json）"),
    ("出力・フォーマット", "--include-partial-messages", "ストリーミングの部分イベントを含める"),
    ("出力・フォーマット", "--include-hook-events", "ライフサイクルイベントを出力ストリームに含める"),
    ("出力・フォーマット", "--verbose", "詳細なターン毎の出力を表示"),
    ("出力・フォーマット", "--max-turns", "エージェントターン数の上限を設定（プリントモード）"),
    ("出力・フォーマット", "--max-budget-usd", "API 呼び出しの最大費用を設定"),
    ("出力・フォーマット", "--json-schema", "バリデート済み JSON スキーマ出力を取得"),
    ("MCP・プラグイン", "--mcp-config", "JSON ファイルまたは文字列から MCP サーバーを読み込む"),
    ("MCP・プラグイン", "--strict-mcp-config", "--mcp-config の MCP サーバーのみを使用"),
    ("MCP・プラグイン", "--plugin-dir", "このセッション限りでディレクトリ/ZIP からプラグインを読み込む"),
    ("MCP・プラグイン", "--plugin-url", "URL から ZIP アーカイブのプラグインを取得"),
    ("その他のフラグ", "--add-dir", "追加の作業ディレクトリを指定"),
    ("その他のフラグ", "--agent", "現在のセッションのエージェントを指定"),
    ("その他のフラグ", "--effort", "モデルの思考量レベルを設定"),
    ("その他のフラグ", "--fallback-model", "プライマリモデル過負荷時のフォールバックモデルを指定"),
    ("その他のフラグ", "--init", "プリントモードで Setup フックを実行"),
    ("その他のフラグ", "--safe-mode", "すべてのカスタマイズを無効にして起動（設定のトラブルシュート用）"),
    ("その他のフラグ", "--bare", "最小モード：フック・スキル・MCP 等の自動検出をスキップ"),
    ("その他のフラグ", "--tmux", "ワークツリー用の tmux セッションを作成"),
    ("その他のフラグ", "--chrome / --no-chrome", "Chrome ブラウザ統合を有効化 / 無効化"),
    ("その他のフラグ", "--remote", "claude.ai に新しい Web セッションを作成"),
    ("その他のフラグ", "--remote-control / --rc", "リモートコントロールを有効にしてセッションを開始"),
    ("その他のフラグ", "--settings", "設定 JSON ファイルまたはインライン JSON 文字列を指定"),
    ("その他のフラグ", "--setting-sources", "読み込む設定ソースをカンマ区切りで指定（user, project, local）"),
    ("その他のフラグ", "--advisor", "サーバー側アドバイザーツールを有効化"),
    ("その他のフラグ", "--debug-file <path>", "デバッグログの出力先ファイルを指定"),
]

ws3.merge_cells("A1:C1")
title3 = ws3["A1"]
title3.value = "Claude Code CLIフラグ・オプション一覧"
title3.font = Font(bold=True, color="FFFFFF", size=14)
title3.fill = PatternFill("solid", fgColor="1F4E79")
title3.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 30

headers3 = ["カテゴリ", "フラグ / コマンド", "説明"]
for col, h in enumerate(headers3, 1):
    cell = ws3.cell(row=2, column=col, value=h)
    header_style(cell)
ws3.row_dimensions[2].height = 22

row = 3
prev_cat = None
for i, (cat, flag, desc) in enumerate(cli_data):
    even = (i % 2 == 0)
    cat_cell = ws3.cell(row=row, column=1, value=cat if cat != prev_cat else "")
    flag_cell = ws3.cell(row=row, column=2, value=flag)
    desc_cell = ws3.cell(row=row, column=3, value=desc)
    if cat != prev_cat:
        category_style(cat_cell)
        prev_cat = cat
    else:
        data_style(cat_cell, even)
    code_style(flag_cell, even)
    data_style(desc_cell, even)
    ws3.row_dimensions[row].height = 18
    row += 1

ws3.column_dimensions["A"].width = 22
ws3.column_dimensions["B"].width = 45
ws3.column_dimensions["C"].width = 55
ws3.freeze_panes = "A3"


# ===================================================
# 保存
# ===================================================
out_path = "/Users/kosakusuima/Desktop/AI Work place/Claude Code Reference/Claude_Code_コマンド一覧.xlsx"
wb.save(out_path)
print(f"saved: {out_path}")
