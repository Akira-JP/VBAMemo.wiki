Welcome to the VBAMemo wiki!
■Range																	
	Range("A1").Select						A1を選択										
	Range("セル名").Select						セル名「セル名」を選択										
																	
■AutoFit																	
	Columns("A").AutoFit						A列の列幅を自動調整										
																	
■Application.Run																	
	Application.Run "GetuserID.xlsm!GetUserID"						GetuserID.xlsmのGetUserIDが実行される										
																	
■変数の宣言																	
	Dim 変数名 As 型名（Integer, String等）																
																	
■For																	
	Dir Lastrow Integer						変数Lastrow宣言										
	Lastrow = ActiveSheet.Range("B1").End(xlDown).Row - 1						アクティブシートのB1列最終行数を取得してLastrowに格納										
																	
	For i = 1 To Lastrow						1から最終行数分実行										
	        Range("A" & i + 1).Select						Ai + 1（最初A2からスタート）を選択										
	        Selection.NumberFormatLocal = "@"						フォーマット「＠」に設定										
	         																
	        Range("A" & i + 1) = i						Ai + 1にiを格納										
	Next																
																	
■ActiveWorkbook.Save																	
	ActiveWorkbook.Save						アクティブブックを上書き保存										
																	
■ファイルの存在確認、削除																	
	'事前掃除																
	Dim delDwnFile As String																
	delDwnFile = "C:\test.xlsx"						変数に対象ファイルパスを格納										
																	
	Dim delUpFile As String																
	delUpFile = "C:\test.csv"						変数に対象ファイルパスを格納										
																	
	If Dir(delDwnFile) <> "" Then																
	    Kill delDwnFile						delDwnFileがあれば削除										
	End If																
																	
	If Dir(delUpFile) <> "" Then																
	    Kill delUpFile						delUpFileがあれば削除										
	End If																
																	
■データインポート																	
	'データインポート																
	  Windows("差分ツール.xlsm").Activate									ブック「差分ツール.xlsm」をアクティブ							
	  Sheets("Menu").Select									シート「Menu」を選択							
	  Application.ScreenUpdating = False									'画面描画を停止							
	  Sheets("Sorce").Select									シート「Sorce」を選択シート「Sorce」を選択							
	  Range("A2").Select									セル「A2」を選択セル「A2」を選択							
	  																
	      With ActiveSheet.QueryTables.Add(Connection:= _																
	        "TEXT;C:\test.csv" _																
	        , Destination:=Range("$A$2"))																
	        .Name = "test"									名前を設定する。ただ、何回も取り込むとtest_1とクエリが増えてしまうので後で消去する必要がある。							
	        .FieldNames = True									データの列見出し（1行目）が太字になる。クエリ用の名前になるのか？							
	        .RowNumbers = False									行番号が表示されるとMicrosoft MSDNにかかれてあったが表示されなかった。表示して欲しくないのでFalseとした。							
	        .FillAdjacentFormulas = False									クエリーテーブルの更新時、数式を自動更新するかを設定する。Falseで自動更新しないように設定。							
	        .PreserveFormatting = True									セル書式を保持するか設定する。trueでセルの書式を保持。							
	        .RefreshOnFileOpen = False									ファイルを開く時データを更新するかを設定する。Falseで更新しない設定。							
	        .RefreshStyle = xlInsertDeleteCells									変更されたレコード（行）の処理を設定する。							
										　xlInsertDeleteCells　←新しいデータのセルを挿入し、使用されていないセルを削除する。							
										　xlInsertEntireRows　←新規データの行全体を挿入し、使用されていないセルはクリアする。							
										　xlOverwriteCells　　←既存のセルを新規データで上書きし、使用されていないセルはクリアする。							
	        .SavePassword = False									パスワードを保存するか設定する。パスワード自体使ったことがないのでFalseとした。							
	        .SaveData = True									今回設定しているクエリデータテーブルをブック保存時に保存するか設定。trueで保存設定している。しかし、何回もマクロ実行毎にクエリを作成しては、エクセルが重くなるため、クエリを実行しデータを取り込んだ後、後述する命令文でクエリを削除している。							
	        .AdjustColumnWidth = True									列の幅を調整する。trueにすると、文字の長さによって列の幅が自動調整される。							
	        .RefreshPeriod = 0									定期的に更新するの時間設定をする。0とすれば定期更新されない。							
	        .TextFilePromptOnRefresh = False									不明。インポートファイル名が可変がどうとか。							
	        .TextFilePlatform = 932									元のファイルの文字コードを設定。これが無いと文字化けする。（私は設定し忘れて文字化けした）932がJapanease Shift-Jis。外部ファイル取り込みウィザードの1/3の元のファイルで文字コードの番号が書かれているので、その他の言語を取り込みたい場合は設定する。							
	        .TextFileStartRow = 1									取り込み開始行の設定。テキストファイルの1行目から取り込むことを設定。							
	        .TextFileParseType = xlDelimited									xlFixedWidth or xlDelimitedの元データの形式の違いでウィザードが変わる。							
	        .TextFileTextQualifier = xlTextQualifierDoubleQuote																
	        .TextFileConsecutiveDelimiter = False																
	        .TextFileTabDelimiter = True																
	        .TextFileSemicolonDelimiter = False																
	        .TextFileCommaDelimiter = True																
	        .TextFileSpaceDelimiter = False																
	        .TextFileColumnDataTypes = Array(2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, _									区切って作成した列のデータ型の設定。							
	        2, 2, 2, 2, 2, 2, 2, 2, 2)									1･･･標準（数値）							
										2･･･文字列							
										5･･･日付							
										9･･･削除（表示しない）							
	        .TextFileTrailingMinusNumbers = True									詳細ボタンで出てくる「-」を数値のマイナス記号にするかの設定。-1000ときたら数値の「-1000」とする							
	        .Refresh BackgroundQuery:=False									定期的に更新する（バックグラウンドで更新する）か設定する。Falseで定期的に更新しない。							
	    End With																
																	
■バックアップ																	
	Windows("GetuserID.xlsm").Activate																
	    Sheets("sheet1").Select																
	    Sheets("sheet1").Copy																
	    ChDir _																
	        "C:\TEST"																
	    ActiveWorkbook.SaveAs Filename:= _																
	        "C:\TEST\sheet1" & Format(Now(), "yyyy-mm-dd-hh-mm-ss") & ".xlsx" _																
	        , FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False																
	 ActiveWorkbook.Close																
	 																
	Windows("GetuserID.xlsm").Activate																
	    Sheets("sheet1").Select																
	    Rows("2:2").Select																
	    Range(Selection, Selection.End(xlDown)).Select																
	    Selection.QueryTable.Delete																
	    Selection.ClearContents																
	  																
	Sheets("sheet2").Select																
																	
	Application.ScreenUpdating = True																
																	
	Windows("GetuserID.xlsx").Activate																
																	
■長い文章を複数行に分けたい場合																	
	"\\y0j2007\業務関連\新システム準備\03.第3フェーズ\202.移行\80.作業\02.取引先（業者）作業\01.差分追加\99.Backup\01.Sorce\Sorce" & Format(Now(), "yyyy-mm-dd-hh-mm-ss") & ".xlsx" _																
	, FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False																
																	
	スペース + アンダーバー																
																	
■MsgBox																	
	混合																
	MsgBox "エラー内容を確認してください。" & vbNewLine & "エラー件数：" & errCount & "件"																
																	
	変数																
	Dir test Strigs																
	MsgBox test																
																	
	直接文字列																
	MsgBox "処理が完了しました。"																
																	
■非表示関連																	
	'イベントをOFF																
	Application.EnableEvents = False																
																	
	'画面描画を停止																
	Application.ScreenUpdating = False																
																	
	'---再計算をオフ																
	ActiveSheet.EnableCalculation = False																
																	
■コピー																	
																	
	書式をSheet1にコピー																
	Range("A2").PasteSpecial Paste:=xlPasteFormats, Operation:=xlPasteSpecialOperationNone																
																	
	値をSheet1にコピー																
	Range("A2").PasteSpecial Paste:=xlPasteValues, Operation:=xlPasteSpecialOperationNone																
																	
	関数をSheet1にコピー																
																	
																	
	数式をSheet1にコピー																
	Range("T2").PasteSpecial Paste:=xlFormulas, Operation:=xlNone, SkipBlanks:=False, Transpose:=False																
																	
■重複データ削除																	
	'重複データを削除																
	Range("A2:J" & Lastrow & "").AdvancedFilter Action:=xlFilterInPlace, Unique:=True																
																	
■行全体、列全体を参照する																	
	Range("A:E").EntireColumn.select																
																	
■フォルダのパス指定																	
	'フォルダのパスを指定してください																
	Const foldPath As String = "C:\"																
																	
■ファイルを開く																	
	Workbooks.Open (foldPath & "\" & "PCログ.xlsx")																
																	
■文字列を結合する																	
	'キー																
	Cells(i, 7) = Cells(i, 1).Value & Cells(i, 5).Value																
																	
	&で結合する																
																	
■データクリア関連																	
	Range("A1").Clear																
	Cells(i, 17).ClearContents																
																	
■対象があればデータ削除																	
	'AD列がブランク以外(/が入っていれば)行削除																
																	
	For i = Range("A2").End(xlDown).row To 2 Step -1																
	  With Cells(i, "AD")																
	      If .Value Like "*/*" Then																
	        .EntireRow.Delete																
	      End If																
	  End With																
	Next i																
																	
■マクロ実行時間算出																	
	'ここから実行時間のカウントを開始します																
	    StartTime = Time																
																	
	'処理																
	    Call before																
	    Call main1																
	    Call main2																
	    Call after1																
	    Call after2																
	    Call after3																
																	
	'処理時間の計算																
	    StopTime = Time																
	    StopTime = StopTime - StartTime																
																	
	    MsgBox "処理が完了しました。所要時間は" & Minute(StopTime) & "分" & _																
	                                      Second(StopTime) & "秒 でした！"																
																	
■バッチファイルをVBAから実行																	
	Dim batFileName As String																
	batFileName = "D:\ttmp.bat"																
	Dim ShellObject As Object																
	Set ShellObject = CreateObject("WScript.Shell")																
	ShellObject.Run batFileName, 0, True						0 = コマンドプロンプト非表示										
							1 = コマンドプロンプト通常表示										
	ShellObject.Run ファイル名, コマンドプロンプト表示, 同期/非同期						2 = コマンドプロンプトを最小化表示										
							3 = コマンドプロンプトを最大化表示										
																	
							True = 同期（バッチファイルの処理が終了するまで止まる）										
							False = 非同期（バッチファイルの処理中も続きのコードを実行する）										
																	
■Excel作成																	
	'作業用Excel 作成																
																	
	    Sheets("Sorce").Select																
	    Sheets("Sorce").Copy																
	    Cells.Select																
	    Selection.Copy																
	    																
	    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _																
	        :=False, Transpose:=False																
	    Application.CutCopyMode = False																
	    ChDir _																
	        "D:\01.確認用Excel"																
	    ActiveWorkbook.SaveAs Filename:= _																
	        "D:\01.確認用Excel\差分データ.xlsx" _																
	        , FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False																
	    Sheets("Sorce").Select																
	    Sheets("Sorce").Name = "wrk"																
	    																
	    																
	    Range("H2").Select																
	    ActiveWindow.FreezePanes = True																
	    																
	    ActiveWorkbook.Save																

------------------------------------------------------------------------------


Attribute VBA_ModuleType=VBAModule
Sub Module1
Sub import()

'データインポート
Windows("Import.xlsm").Activate
Sheets("Menu").Select

'画面描写非表示
Application.ScreenUpdating = False

'アクティブシートの切り替え
ActiveWorkbook.Worksheets("import").Activate
'アクティブシートの内容を全て削除
ActiveSheet.Cells.Clear

Sheets("import").Select
Range("A1").Select
            
    With ActiveSheet.QueryTables.Add(Connection:= _
        "TEXT;D:\AgtWorkLog.csv" _
        , Destination:=Range("$A$1"))
        .Name = "LOG"
        .FieldNames = True
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .RefreshPeriod = 0
        .TextFilePromptOnRefresh = False
        .TextFilePlatform = 65001
        .TextFileStartRow = 1
        .TextFileParseType = xlDelimited
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .TextFileConsecutiveDelimiter = False
        .TextFileTabDelimiter = True
        .TextFileSemicolonDelimiter = False
        .TextFileCommaDelimiter = True
        .TextFileSpaceDelimiter = False
        .TextFileColumnDataTypes = Array(2, 2, 2, 2, 2, 2)
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
    End With
    
    Columns("A:F").AutoFit

End Sub
Sub backup()

    Dim BKFile As String
    BKFile = "D:\Import.xlsx"
    
    If Dir(BKFile) <> "" Then
        Workbooks.Open "D:\Import.xlsx"
        Windows("Import.xlsx").Activate
        Sheets("Imp").Select
        Sheets("Imp").copy
        ChDir _
            "D:\"
        ActiveWorkbook.SaveAs Filename:= _
            "D:\Import" & Format(Now(), "yyyy-mm-dd-hh-mm-ss") & ".xlsx" _
            , FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
        ActiveWorkbook.Close
        
        'Import.xlsx削除
        Kill BKFile
    End If

End Sub
Sub copy()

    Windows("Import.xlsm").Activate
    Sheets("Import").Select
    Sheets("Import").copy
    Cells.Select
    Selection.copy
    
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Application.CutCopyMode = False
    ChDir _
        "D:\"
    ActiveWorkbook.SaveAs Filename:= _
        "D:\Import.xlsx" _
        , FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
    Sheets("Import").Select
    Sheets("Import").Name = "Imp"
        
    Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    '上書き保存
    ActiveWorkbook.Save
    
    'ブックを閉じる
    ActiveWorkbook.Close
    
    'アクティブブックの切り替え
    Windows("Import.xlsm").Activate
    
    'アクティブシートの切り替え
    ActiveWorkbook.Worksheets("import").Activate
    
    'アクティブシートの内容を全て削除
    ActiveSheet.Cells.Clear
    
    'アクティブシートの列幅変更
    ActiveSheet.Columns("B").ColumnWidth = 8.43
    
    'アクティブシートの切り替え
    ActiveWorkbook.Worksheets("Menu").Activate

End Sub
End Sub


- - - - - - - - - >3 - - - - - - - - - - -

Attribute VBA_ModuleType=VBAModule
Sub Module2
Sub Main()

    'ここから実行時間のカウントを開始します
    StartTime = Time

    Application.Run "Import.xlsm!import"
    Application.Run "Import.xlsm!backup"
    Application.Run "Import.xlsm!copy"
    
    '処理時間の計算
    StopTime = Time
    StopTime = StopTime - StartTime
    
    MsgBox "処理が完了しました。所要時間は" & Minute(StopTime) & "分" & _
           Second(StopTime) & "秒 でした！"

End Sub
End Sub
