Imports System.Collections.Generic
Imports System.IO
Imports System.Security.Cryptography
Imports System.Text

' --selftest: ダミーxlsxを生成して点検結果と元ファイル不変更を自動検証する。
Public Module SelfTestRunner

    Private _pass As Integer
    Private _fail As Integer
    Private _lines As New List(Of String)()

    Public Function Run(outputDir As String) As Integer
        _pass = 0
        _fail = 0
        _lines = New List(Of String)()
        Directory.CreateDirectory(outputDir)
        Dim dataDir = Path.Combine(outputDir, "testdata")
        Directory.CreateDirectory(dataDir)

        Dim goodPath = Path.Combine(dataDir, "sample-good.xlsx")
        Dim badPath = Path.Combine(dataDir, "sample-bad.xlsx")
        Dim brokenPath = Path.Combine(dataDir, "sample-broken.xlsx")
        Dim textPath = Path.Combine(dataDir, "sample.txt")
        TestDataFactory.CreateGood(goodPath)
        TestDataFactory.CreateBad(badPath)
        TestDataFactory.CreateBroken(brokenPath)
        File.WriteAllText(textPath, "dummy", New UTF8Encoding(False))

        Dim hashesBefore As New Dictionary(Of String, String)()
        For Each p In {goodPath, badPath, brokenPath, textPath}
            hashesBefore(p) = HashOf(p)
        Next

        Dim options As New InspectionOptions()
        Dim good = XlsxInspector.Inspect(goodPath, options)
        Dim bad = XlsxInspector.Inspect(badPath, options)
        Dim broken = XlsxInspector.Inspect(brokenPath, options)
        Dim textReport = XlsxInspector.Inspect(textPath, options)

        ' 良いファイル: ×なし、主要項目が○
        Check("良いファイル: ×なし", good.NgCount = 0)
        Check("良いファイル: 印刷設定○", SeverityOf(good, "印刷設定", "印刷設定") = CheckSeverity.Ok)
        Check("良いファイル: 外部リンク○", SeverityOf(good, "外部リンク", "外部リンク") = CheckSeverity.Ok)
        Check("良いファイル: 表記ゆれ○(サーバー単独は誤検出しない)",
              SeverityOf(good, "表記ゆれ", "表記ゆれ") = CheckSeverity.Ok)
        Check("良いファイル: エラー値○", SeverityOf(good, "エラー", "エラー値") = CheckSeverity.Ok)
        Check("良いファイル: 非表示シート○", SeverityOf(good, "シート構成", "非表示シート") = CheckSeverity.Ok)
        Check("良いファイル: 作成者情報○", SeverityOf(good, "個人情報", "作成者情報") = CheckSeverity.Ok)
        Check("良いファイル: 非表示セルの入力○", SeverityOf(good, "非表示", "非表示セルの入力") = CheckSeverity.Ok)
        Check("良いファイル: 数式1件", DetailOf(good, "数式", "数式セル").Contains("1件"))

        ' 悪いファイル: 各問題を検出
        Check("悪いファイル: 総合×", bad.Overall = CheckSeverity.Ng)
        Check("悪いファイル: 外部リンク×", SeverityOf(bad, "外部リンク", "外部リンク") = CheckSeverity.Ng)
        Check("悪いファイル: 外部リンク先はファイル名のみ表示",
              DetailOf(bad, "外部リンク", "外部リンク").Contains("集計用ブック.xlsx"))
        Check("外部参照の定義名を表示", DetailOf(bad, "外部リンク", "外部リンク").Contains("外部金額"))
        Check("悪いファイル: 完全非表示シート×",
              SeverityOf(bad, "シート構成", "完全非表示シート") = CheckSeverity.Ng)
        Check("悪いファイル: 非表示シート△",
              SeverityOf(bad, "シート構成", "非表示シート") = CheckSeverity.Warn)
        Check("悪いファイル: 既定シート名△", SeverityOf(bad, "シート構成", "シート名") = CheckSeverity.Warn)
        Check("悪いファイル: 印刷設定×(ページ設定なし)",
              SeverityOf(bad, "印刷設定", "印刷設定") = CheckSeverity.Ng)
        Check("悪いファイル: 非表示行・列△", SeverityOf(bad, "非表示", "非表示の行・列") = CheckSeverity.Warn)
        Check("悪いファイル: 非表示セルの入力△", SeverityOf(bad, "非表示", "非表示セルの入力") = CheckSeverity.Warn)
        Check("悪いファイル: 非表示行の入力を番地と内容で表示",
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("Sheet1!A2") AndAlso
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("非表示行"))
        Check("悪いファイル: 非表示列の入力を番地で表示",
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("Sheet1!C3") AndAlso
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("非表示列"))
        Check("悪いファイル: 非表示シートの入力を一覧化",
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("作業用!A1") AndAlso
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("作業メモ"))
        Check("悪いファイル: 完全非表示シートの入力を一覧化",
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("秘密!A1") AndAlso
              DetailOf(bad, "非表示", "非表示セルの入力").Contains("非公開メモ"))
        Check("悪いファイル: 表示中のセルは非表示入力に含めない",
              Not DetailOf(bad, "非表示", "非表示セルの入力").Contains("Sheet1!A1"))
        Check("悪いファイル: エラー値×", SeverityOf(bad, "エラー", "エラー値") = CheckSeverity.Ng)
        Check("悪いファイル: エラー値の場所表示",
              DetailOf(bad, "エラー", "エラー値").Contains("#DIV/0!"))
        Dim sheetErrors = bad.Items.Find(Function(item) item.Category = "エラー" AndAlso item.Target = "Sheet1" AndAlso item.Title = "エラー値のセル")
        Dim sheetLinks = bad.Items.Find(Function(item) item.Category = "外部リンク" AndAlso item.Target = "Sheet1" AndAlso item.Title = "外部参照の数式")
        Check("シート別エラー値: 番地と複数のエラー値", sheetErrors IsNot Nothing AndAlso
              sheetErrors.Detail.Contains("A3 (#DIV/0!)") AndAlso sheetErrors.Detail.Contains("D3 (#VALUE!)"))
        Check("シート別外部参照: インデックスとリンク先", sheetLinks IsNot Nothing AndAlso
              sheetLinks.Detail.Contains("C3: =[1]集計!A1") AndAlso sheetLinks.Detail.Contains("集計用ブック.xlsx"))
        Check("シート別外部参照: 定義名とファイル名の直接参照", sheetLinks IsNot Nothing AndAlso
              sheetLinks.Detail.Contains("E3: =外部金額*2") AndAlso sheetLinks.Detail.Contains("G3:") AndAlso
              sheetLinks.Detail.Contains("別ブック.xlsx"))
        Check("シート別外部参照: テーブルの構造化参照は除外", sheetLinks IsNot Nothing AndAlso
              Not sheetLinks.Detail.Contains("F3:"))
        Check("悪いファイル: 壊れた参照×", SeverityOf(bad, "エラー", "壊れた参照") = CheckSeverity.Ng)
        Check("悪いファイル: 未計算の数式△", SeverityOf(bad, "エラー", "未計算の数式") = CheckSeverity.Warn)
        Check("悪いファイル: 表記ゆれ△(サーバー/サーバ)",
              SeverityOf(bad, "表記ゆれ", "表記ゆれ: サーバー系") = CheckSeverity.Warn)
        Check("悪いファイル: 全角英数字△", SeverityOf(bad, "表記ゆれ", "全角英数字") = CheckSeverity.Warn)
        Check("悪いファイル: 半角カタカナ△", SeverityOf(bad, "表記ゆれ", "半角カタカナ") = CheckSeverity.Warn)
        Check("悪いファイル: コメント△", SeverityOf(bad, "残り物", "コメント") = CheckSeverity.Warn)
        Check("悪いファイル: マクロ△", SeverityOf(bad, "残り物", "マクロ") = CheckSeverity.Warn)
        Check("悪いファイル: 作成者情報△", SeverityOf(bad, "個人情報", "作成者情報") = CheckSeverity.Warn)
        Check("悪いファイル: 作成者名そのものは表示しない",
              Not DetailOf(bad, "個人情報", "作成者情報").Contains("作成者サンプル"))
        Check("悪いファイル: カーソル位置△", SeverityOf(bad, "見た目", "カーソル位置") = CheckSeverity.Warn)
        Check("悪いファイル: フィルター△", SeverityOf(bad, "見た目", "フィルター") = CheckSeverity.Warn)
        Check("全項目に直し方または○の理由がある",
              bad.Items.TrueForAll(Function(i) i.Severity = CheckSeverity.Ok OrElse i.Fix <> ""))

        ' 壊れたファイル・対象外形式
        Check("壊れたxlsx: ×", broken.Overall = CheckSeverity.Ng)
        Check("対象外形式(.txt): ×", textReport.Overall = CheckSeverity.Ng)

        ' 辞書のパース
        Dim groups = NotationDictionary.Parse("# コメント" & vbLf & "サーバー|サーバ" & vbLf & "単独行" & vbLf)
        Check("辞書パース: 1グループ", groups.Count = 1 AndAlso groups(0).Count = 2)
        Dim counts = NotationDictionary.CountVariants("サーバーとサーバーとサーバ",
                                                     New List(Of String)({"サーバー", "サーバ"}))
        Check("表記ゆれ集計: 包含関係を正しく数える",
              counts("サーバー") = 2 AndAlso counts("サーバ") = 1)

        ' 元ファイル不変更(ハッシュ)
        Dim unchanged = True
        For Each kv In hashesBefore
            If HashOf(kv.Key) <> kv.Value Then unchanged = False
        Next
        Check("元ファイル不変更(全件ハッシュ一致)", unchanged)

        _lines.Add("selftest (無料版): " & _pass & "件合格 / " & _fail & "件不合格")
        Dim reportPath = Path.Combine(outputDir, "selftest-report.txt")
        File.WriteAllLines(reportPath, _lines, New UTF8Encoding(False))
        For Each line In _lines
            Console.WriteLine(line)
        Next
        Return If(_fail = 0, 0, 1)
    End Function

    Private Function SeverityOf(report As InspectionReport, category As String,
                                titlePart As String) As CheckSeverity
        Dim item = report.Find(category, titlePart)
        If item Is Nothing Then Return CType(-1, CheckSeverity)
        Return item.Severity
    End Function

    Private Function DetailOf(report As InspectionReport, category As String, titlePart As String) As String
        Dim item = report.Find(category, titlePart)
        Return If(item Is Nothing, "", item.Detail)
    End Function

    Private Function HashOf(path As String) As String
        Using sha = SHA256.Create()
            Using fs As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                Return Convert.ToHexString(sha.ComputeHash(fs))
            End Using
        End Using
    End Function

    Private Sub Check(name As String, ok As Boolean)
        If ok Then
            _pass += 1
            _lines.Add("[合格] " & name)
        Else
            _fail += 1
            _lines.Add("[不合格] " & name)
        End If
    End Sub
End Module
