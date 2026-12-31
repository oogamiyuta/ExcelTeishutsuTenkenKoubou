Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Xml.Linq

' xlsx(xlsm含む)を読み取り専用で開き、Open XML(ZIP+XML)を自前解析して点検する。
' 外部ライブラリは使わない(ライセンス判断は THIRD_PARTY_NOTICES.md 参照)。
' 点検対象ファイルは一切変更しない。
Public Module XlsxInspector

    Private ReadOnly NsMain As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private ReadOnly NsR As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    Private ReadOnly NsRel As XNamespace = "http://schemas.openxmlformats.org/package/2006/relationships"
    Private ReadOnly NsDc As XNamespace = "http://purl.org/dc/elements/1.1/"
    Private ReadOnly NsCp As XNamespace = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"

    Private Class SheetInfo
        Public Name As String = ""
        Public State As String = "visible"
        Public Path As String = ""
    End Class

    Public Function Inspect(path As String, options As InspectionOptions) As InspectionReport
        If options Is Nothing Then options = New InspectionOptions()
        Dim report As New InspectionReport() With {.FileName = IO.Path.GetFileName(path)}

        Dim ext = IO.Path.GetExtension(path).ToLowerInvariant()
        If ext <> ".xlsx" AndAlso ext <> ".xlsm" Then
            Add(report, "ファイル", report.FileName, "ファイル形式", CheckSeverity.Ng,
                "対応形式は .xlsx / .xlsm です(このファイルは " & ext & ")",
                "Excelで「Excelブック(.xlsx)」として保存し直してください")
            Return report
        End If
        If Not File.Exists(path) Then
            Add(report, "ファイル", report.FileName, "ファイルの存在", CheckSeverity.Ng,
                "ファイルが見つかりません", "ファイルの場所を確認してください")
            Return report
        End If

        Dim entries As New Dictionary(Of String, ZipArchiveEntry)(StringComparer.OrdinalIgnoreCase)
        Try
            Using fs As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                Using zip As New ZipArchive(fs, ZipArchiveMode.Read)
                    For Each entry In zip.Entries
                        entries(entry.FullName.Replace("\"c, "/"c)) = entry
                    Next
                    InspectZip(report, entries, options, ext)
                End Using
            End Using
        Catch ex As InvalidDataException
            Add(report, "ファイル", report.FileName, "ファイル形式", CheckSeverity.Ng,
                "xlsxとして開けません(ZIP構造が壊れている可能性があります)",
                "Excelで開けるか確認し、開ける場合は別名で保存し直してください")
        Catch ex As Exception
            Add(report, "ファイル", report.FileName, "読み取り", CheckSeverity.Ng,
                "読み取りに失敗しました: " & ex.Message,
                "ファイルが他のソフトで開かれていないか確認してください")
        End Try
        Return report
    End Function

    Private Sub InspectZip(report As InspectionReport, entries As Dictionary(Of String, ZipArchiveEntry),
                           options As InspectionOptions, ext As String)
        Dim workbook = LoadXml(entries, "xl/workbook.xml")
        If workbook Is Nothing Then
            Add(report, "ファイル", report.FileName, "ファイル形式", CheckSeverity.Ng,
                "xl/workbook.xml がなく、xlsxとして認識できません",
                "Excelで「Excelブック(.xlsx)」として保存し直してください")
            Return
        End If
        Add(report, "ファイル", report.FileName, "ファイル形式", CheckSeverity.Ok,
            "xlsxとして読み取れました", "")

        ' ---- シート一覧 ----
        Dim rels = LoadRels(entries, "xl/_rels/workbook.xml.rels")
        Dim sheets As New List(Of SheetInfo)()
        Dim sheetsEl = workbook.Root.Element(NsMain + "sheets")
        If sheetsEl IsNot Nothing Then
            For Each sheetEl In sheetsEl.Elements(NsMain + "sheet")
                Dim info As New SheetInfo() With {
                    .Name = Attr(sheetEl, "name"),
                    .State = If(Attr(sheetEl, "state") = "", "visible", Attr(sheetEl, "state"))
                }
                Dim rid = Attr(sheetEl, NsR + "id")
                If rels.ContainsKey(rid) Then info.Path = NormalizePart("xl", rels(rid))
                sheets.Add(info)
            Next
        End If

        ' ---- 定義名(印刷範囲・印刷タイトル・壊れた参照) ----
        Dim printAreas As New HashSet(Of Integer)()
        Dim printTitles As New HashSet(Of Integer)()
        Dim brokenNames As New List(Of String)()
        Dim externalNames As New List(Of XElement)()
        Dim definedEl = workbook.Root.Element(NsMain + "definedNames")
        If definedEl IsNot Nothing Then
            For Each dn In definedEl.Elements(NsMain + "definedName")
                Dim dnName = Attr(dn, "name")
                Dim localIdText = Attr(dn, "localSheetId")
                Dim localId As Integer
                Dim hasLocal = Integer.TryParse(localIdText, localId)
                If dnName = "_xlnm.Print_Area" AndAlso hasLocal Then printAreas.Add(localId)
                If dnName = "_xlnm.Print_Titles" AndAlso hasLocal Then printTitles.Add(localId)
                If dn.Value.Contains("#REF!") Then brokenNames.Add(dnName)
                externalNames.Add(dn)
            Next
        End If

        ' ---- 共有文字列(表記ゆれ・文字種チェック用) ----
        Dim allText As New StringBuilder()
        Dim sharedStrings As New List(Of String)()
        Dim sharedDoc = LoadXml(entries, "xl/sharedStrings.xml")
        If sharedDoc IsNot Nothing Then
            For Each si In sharedDoc.Root.Elements(NsMain + "si")
                sharedStrings.Add(String.Concat(si.Descendants(NsMain + "t").Select(Function(t) t.Value)))
            Next
            For Each t In sharedDoc.Descendants(NsMain + "t")
                allText.Append(t.Value).Append(vbLf)
            Next
        End If
        For Each sheet In sheets
            allText.Append(sheet.Name).Append(vbLf)
        Next

        ' ---- シート構成チェック ----
        Dim hiddenSheets As New List(Of String)()
        Dim veryHiddenSheets As New List(Of String)()
        Dim defaultNameSheets As New List(Of String)()
        For Each sheet In sheets
            If sheet.State = "hidden" Then hiddenSheets.Add(sheet.Name)
            If sheet.State = "veryHidden" Then veryHiddenSheets.Add(sheet.Name)
            If IsDefaultSheetName(sheet.Name) Then defaultNameSheets.Add(sheet.Name)
        Next
        If hiddenSheets.Count > 0 Then
            Add(report, "シート構成", "ブック全体", "非表示シート", options.HiddenSheetSeverity,
                "非表示のシートがあります: " & String.Join("、", hiddenSheets),
                "作業用シートが残っていないか確認し、不要なら削除してください")
        ElseIf veryHiddenSheets.Count = 0 Then
            Add(report, "シート構成", "ブック全体", "非表示シート", CheckSeverity.Ok,
                "非表示シートはありません(全" & sheets.Count & "シート)", "")
        End If
        If veryHiddenSheets.Count > 0 Then
            Add(report, "シート構成", "ブック全体", "完全非表示シート", CheckSeverity.Ng,
                "完全非表示(veryHidden)のシートがあります: " & String.Join("、", veryHiddenSheets),
                "提出前にシートを表示して内容を確認するか、不要なら削除してください")
        End If
        If defaultNameSheets.Count > 0 Then
            Add(report, "シート構成", "ブック全体", "シート名", CheckSeverity.Warn,
                "既定のシート名のままです: " & String.Join("、", defaultNameSheets),
                "内容が分かるシート名に変更してください")
        Else
            Add(report, "シート構成", "ブック全体", "シート名", CheckSeverity.Ok,
                "既定名(Sheet1等)のシートはありません", "")
        End If

        ' ---- シートごとの点検 ----
        Dim errorCells As New List(Of String)()
        Dim refFormulas As New List(Of String)()
        Dim externalFormulas As New List(Of String)()
        Dim uncalculated As Integer = 0
        Dim formulaCount As Integer = 0
        Dim mergedCount As Integer = 0
        Dim hyperlinkCount As Integer = 0
        Dim hiddenInputCells As New List(Of String)()

        Dim sheetFindings As New List(Of CheckItem)()
        Dim externalTargets As New List(Of String)()
        Dim externalRefs = workbook.Root.Element(NsMain + "externalReferences")
        If externalRefs IsNot Nothing Then
            For Each externalRef In externalRefs.Elements(NsMain + "externalReference")
                Dim target = ""
                Dim rid = Attr(externalRef, NsR + "id")
                If rels.ContainsKey(rid) Then
                    Dim part = NormalizePart("xl", rels(rid))
                    Dim partDoc = LoadXml(entries, part)
                    Dim book = If(partDoc Is Nothing, Nothing, partDoc.Root.Element(NsMain + "externalBook"))
                    If book IsNot Nothing Then
                        Dim partDir = part.Substring(0, part.LastIndexOf("/"c))
                        Dim partRels = LoadRels(entries, partDir & "/_rels/" & IO.Path.GetFileName(part) & ".rels")
                        Dim bookRid = Attr(book, NsR + "id")
                        If partRels.ContainsKey(bookRid) Then target = ExternalFileName(partRels(bookRid))
                    End If
                End If
                externalTargets.Add(target)
            Next
        End If

        Dim externalDefinedNames As New List(Of String)()
        For Each dn In externalNames
            Dim localId As Integer = -1
            Integer.TryParse(Attr(dn, "localSheetId"), localId)
            Dim nameTargets As New List(Of String)()
            If HasExternalReference(dn.Value, localId, externalNames, externalTargets,
                                    New HashSet(Of String)(StringComparer.OrdinalIgnoreCase), nameTargets) Then
                externalDefinedNames.Add(Attr(dn, "name"))
            End If
        Next

        For i = 0 To sheets.Count - 1
            Dim sheet = sheets(i)
            Dim doc = If(sheet.Path = "", Nothing, LoadXml(entries, sheet.Path))
            If doc Is Nothing Then
                Add(report, "シート構成", sheet.Name, "シート読み取り", CheckSeverity.Ng,
                    "シートのデータが読み取れません", "Excelで開いて保存し直してください")
                Continue For
            End If
            Dim root = doc.Root

            ' 印刷設定
            CheckPrintSettings(report, root, sheet, printAreas.Contains(i), printTitles.Contains(i), options)

            ' 非表示の行・列(列はセル走査より前に範囲として集める)
            Dim hiddenRows = 0
            Dim hiddenColRanges As New List(Of Tuple(Of Integer, Integer))()
            Dim hiddenCols = 0
            Dim colsElPre = root.Element(NsMain + "cols")
            If colsElPre IsNot Nothing Then
                For Each col In colsElPre.Elements(NsMain + "col")
                    If Attr(col, "hidden") = "1" Then
                        hiddenCols += 1
                        Dim minCol As Integer, maxCol As Integer
                        If Integer.TryParse(Attr(col, "min"), minCol) AndAlso
                           Integer.TryParse(Attr(col, "max"), maxCol) Then
                            hiddenColRanges.Add(Tuple.Create(minCol, maxCol))
                        End If
                    End If
                Next
            End If
            Dim sheetHidden = sheet.State <> "visible"
            Dim sheetData = root.Element(NsMain + "sheetData")
            Dim cellCount = 0
            Dim sheetErrors As New List(Of String)()
            Dim sheetExternal As New List(Of String)()
            Dim sharedFormulas As New Dictionary(Of String, String)()
            If sheetData IsNot Nothing Then
                For Each formula In sheetData.Descendants(NsMain + "f")
                    If Attr(formula, "t") = "shared" AndAlso formula.Value <> "" Then
                        sharedFormulas(Attr(formula, "si")) = formula.Value
                    End If
                Next
            End If
            If sheetData IsNot Nothing Then
                For Each row In sheetData.Elements(NsMain + "row")
                    Dim rowHidden = Attr(row, "hidden") = "1"
                    If rowHidden Then hiddenRows += 1
                    For Each c In row.Elements(NsMain + "c")
                        cellCount += 1
                        Dim cellRef = sheet.Name & "!" & Attr(c, "r")
                        Dim cellType = Attr(c, "t")
                        Dim vEl = c.Element(NsMain + "v")
                        Dim fEl = c.Element(NsMain + "f")
                        If cellType = "e" AndAlso vEl IsNot Nothing Then
                            errorCells.Add(cellRef & " (" & vEl.Value & ")")
                            sheetErrors.Add(Attr(c, "r") & " (" & vEl.Value & ")")
                        End If
                        If fEl IsNot Nothing Then
                            formulaCount += 1
                            If fEl.Value.Contains("#REF!") Then refFormulas.Add(cellRef)
                            If fEl.Value.Contains("[") Then externalFormulas.Add(cellRef)
                            Dim formula = fEl.Value
                            If formula = "" AndAlso Attr(fEl, "t") = "shared" AndAlso
                               sharedFormulas.ContainsKey(Attr(fEl, "si")) Then
                                formula = sharedFormulas(Attr(fEl, "si"))
                            End If
                            Dim targets As New List(Of String)()
                            If HasExternalReference(formula, i, externalNames, externalTargets,
                                                    New HashSet(Of String)(StringComparer.OrdinalIgnoreCase), targets) Then
                                Dim detail = Attr(c, "r") & ": =" & formula
                                If targets.Count > 0 Then detail &= " (リンク先: " & String.Join("、", targets.Distinct()) & ")"
                                If fEl.Value = "" Then detail &= " (共有数式の元)"
                                sheetExternal.Add(detail)
                            End If
                            If vEl Is Nothing Then uncalculated += 1
                        End If
                        If cellType = "inlineStr" Then
                            For Each t In c.Descendants(NsMain + "t")
                                allText.Append(t.Value).Append(vbLf)
                            Next
                        End If
                        ' 非表示の場所に残った入力の検出(読み取り専用)
                        Dim displayValue = GetCellDisplayValue(c, cellType, vEl, fEl, sharedStrings)
                        If displayValue.Trim() <> "" Then
                            Dim colHidden = IsHiddenColumn(Attr(c, "r"), hiddenColRanges)
                            If sheetHidden OrElse rowHidden OrElse colHidden Then
                                Dim reasons As New List(Of String)()
                                If sheetHidden Then reasons.Add(If(sheet.State = "veryHidden", "完全非表示シート", "非表示シート"))
                                If rowHidden Then reasons.Add("非表示行")
                                If colHidden Then reasons.Add("非表示列")
                                hiddenInputCells.Add(cellRef & ": " & SummarizeValue(displayValue) &
                                                     " (" & String.Join("・", reasons) & ")")
                            End If
                        End If
                    Next
                Next
            End If
            If sheetErrors.Count > 0 Then
                sheetFindings.Add(New CheckItem() With {.Category = "エラー", .Target = sheet.Name,
                    .Title = "エラー値のセル", .Severity = CheckSeverity.Ng,
                    .Detail = "計算結果がエラーのセル: " & String.Join("、", sheetErrors),
                    .Fix = "数式と参照先を見直してエラーを解消してください"})
            End If
            If sheetExternal.Count > 0 Then
                sheetFindings.Add(New CheckItem() With {.Category = "外部リンク", .Target = sheet.Name,
                    .Title = "外部参照の数式", .Severity = options.ExternalLinkSeverity,
                    .Detail = "外部ファイルを参照する数式: " & String.Join("、", sheetExternal),
                    .Fix = "提出先でリンク先を開けない場合があるため、参照を確認してください"})
            End If
            If hiddenRows > 0 OrElse hiddenCols > 0 Then
                Add(report, "非表示", sheet.Name, "非表示の行・列", CheckSeverity.Warn,
                    "非表示の行 " & hiddenRows & "行 / 列 " & hiddenCols & "列分あります",
                    "隠したデータが提出先に見えても問題ないか確認してください")
            Else
                Add(report, "非表示", sheet.Name, "非表示の行・列", CheckSeverity.Ok,
                    "非表示の行・列はありません", "")
            End If

            If cellCount = 0 Then
                Add(report, "シート構成", sheet.Name, "空シート", CheckSeverity.Warn,
                    "入力のあるセルがありません",
                    "不要なシートなら削除してください")
            End If

            ' アクティブセル
            Dim selection = root.Descendants(NsMain + "selection").FirstOrDefault()
            Dim activeCell = If(selection Is Nothing, "", Attr(selection, "activeCell"))
            If activeCell <> "" AndAlso activeCell <> "A1" Then
                Add(report, "見た目", sheet.Name, "カーソル位置", CheckSeverity.Warn,
                    "開いたときのカーソルが " & activeCell & " にあります",
                    "保存前にA1セルを選んでおくと、提出先で開いたときに先頭が見えます")
            End If

            Dim mergedEl = root.Element(NsMain + "mergeCells")
            If mergedEl IsNot Nothing Then mergedCount += mergedEl.Elements(NsMain + "mergeCell").Count()
            Dim linksEl = root.Element(NsMain + "hyperlinks")
            If linksEl IsNot Nothing Then hyperlinkCount += linksEl.Elements(NsMain + "hyperlink").Count()
            If root.Element(NsMain + "autoFilter") IsNot Nothing Then
                Add(report, "見た目", sheet.Name, "フィルター", CheckSeverity.Warn,
                    "オートフィルターが設定されています",
                    "絞り込みで一部の行が隠れたままになっていないか確認してください")
            End If
        Next

        ' ---- 非表示の場所に残った入力の一覧 ----
        If hiddenInputCells.Count > 0 Then
            Dim detail = "非表示の場所に値のあるセルが " & hiddenInputCells.Count & "件あります: " &
                         String.Join("、", hiddenInputCells.Take(20))
            If hiddenInputCells.Count > 20 Then detail &= " ほか" & (hiddenInputCells.Count - 20) & "件"
            Add(report, "非表示", "ブック全体", "非表示セルの入力", options.HiddenSheetSeverity,
                detail,
                "シート・行・列を表示して内容を確認し、提出先に見せたくない入力があれば削除してください")
        Else
            Add(report, "非表示", "ブック全体", "非表示セルの入力", CheckSeverity.Ok,
                "非表示シート・非表示の行・列に値のあるセルはありません", "")
        End If

        ' ---- 外部リンク ----
        Dim externalLinkParts = entries.Keys.Where(
            Function(k) k.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase) AndAlso
                        k.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToList()
        If externalLinkParts.Count > 0 OrElse externalFormulas.Count > 0 OrElse externalDefinedNames.Count > 0 OrElse
           sheetFindings.Any(Function(item) item.Category = "外部リンク") Then
            Dim targets As New List(Of String)()
            For Each part In externalLinkParts
                Dim relPath = "xl/externalLinks/_rels/" & IO.Path.GetFileName(part) & ".rels"
                For Each target In LoadRels(entries, relPath).Values
                    ' 実パスを出さないようファイル名だけ表示する
                    targets.Add(IO.Path.GetFileName(target.Replace("/"c, "\"c)))
                Next
            Next
            Dim detail = "他のブックへの外部リンクがあります"
            If targets.Count > 0 Then detail &= ": " & String.Join("、", targets.Distinct())
            If externalDefinedNames.Count > 0 Then detail &= " / 外部参照の定義名: " & String.Join("、", externalDefinedNames)
            If externalFormulas.Count > 0 Then
                detail &= " / 外部参照の数式 " & externalFormulas.Count & "件(" &
                          String.Join("、", externalFormulas.Take(5)) & ")"
            End If
            Add(report, "外部リンク", "ブック全体", "外部リンク", options.ExternalLinkSeverity,
                detail,
                "提出先ではリンク先が開けず値が古いままになります。値貼り付け等で切り離してください")
        Else
            Add(report, "外部リンク", "ブック全体", "外部リンク", CheckSeverity.Ok,
                "他のブックへの外部リンクはありません", "")
        End If

        ' ---- エラー値・壊れた参照 ----
        If errorCells.Count > 0 Then
            Add(report, "エラー", "ブック全体", "エラー値", CheckSeverity.Ng,
                "エラー値のセルが " & errorCells.Count & "件あります: " &
                String.Join("、", errorCells.Take(8)),
                "数式と参照先を見直してエラーを解消してください")
        Else
            Add(report, "エラー", "ブック全体", "エラー値", CheckSeverity.Ok,
                "エラー値(#DIV/0!等)のセルはありません", "")
        End If
        report.Items.AddRange(sheetFindings)
        If refFormulas.Count > 0 OrElse brokenNames.Count > 0 Then
            Dim detailParts As New List(Of String)()
            If refFormulas.Count > 0 Then detailParts.Add("#REF!を含む数式 " & refFormulas.Count & "件(" &
                                                          String.Join("、", refFormulas.Take(5)) & ")")
            If brokenNames.Count > 0 Then detailParts.Add("壊れた名前定義: " & String.Join("、", brokenNames.Take(5)))
            Add(report, "エラー", "ブック全体", "壊れた参照", CheckSeverity.Ng,
                String.Join(" / ", detailParts),
                "削除したシート・セルへの参照が残っています。数式と名前の管理を見直してください")
        Else
            Add(report, "エラー", "ブック全体", "壊れた参照", CheckSeverity.Ok,
                "#REF!を含む数式・名前定義はありません", "")
        End If
        If uncalculated > 0 Then
            Add(report, "エラー", "ブック全体", "未計算の数式", CheckSeverity.Warn,
                "計算結果が保存されていない数式が " & uncalculated & "件あります",
                "Excelで開いて再計算・保存してから提出してください")
        End If
        Add(report, "数式", "ブック全体", "数式セル", CheckSeverity.Ok,
            "数式セルは " & formulaCount & "件です", "")

        ' ---- 表記ゆれ・文字種 ----
        CheckNotation(report, allText.ToString(), options)

        ' ---- コメント・マクロ・個人情報・その他 ----
        Dim commentParts = entries.Keys.Where(
            Function(k) (k.StartsWith("xl/comments", StringComparison.OrdinalIgnoreCase) OrElse
                         k.StartsWith("xl/threadedComments/", StringComparison.OrdinalIgnoreCase)) AndAlso
                        k.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).Count()
        If commentParts > 0 Then
            Add(report, "残り物", "ブック全体", "コメント", CheckSeverity.Warn,
                "コメント(メモ)が残っています",
                "提出前にコメントを確認し、不要なら削除してください")
        Else
            Add(report, "残り物", "ブック全体", "コメント", CheckSeverity.Ok,
                "コメント(メモ)は残っていません", "")
        End If

        If entries.ContainsKey("xl/vbaProject.bin") Then
            Add(report, "残り物", "ブック全体", "マクロ", options.MacroSeverity,
                "マクロ(VBA)が含まれています" & If(ext = ".xlsx", "(.xlsxなのにマクロ部品が残っています)", ""),
                "提出先でマクロがブロックされる場合があります。不要なら.xlsxで保存し直してください")
        Else
            Add(report, "残り物", "ブック全体", "マクロ", CheckSeverity.Ok,
                "マクロは含まれていません", "")
        End If

        Dim coreDoc = LoadXml(entries, "docProps/core.xml")
        Dim creator = ""
        Dim lastModifiedBy = ""
        If coreDoc IsNot Nothing Then
            Dim creatorEl = coreDoc.Root.Element(NsDc + "creator")
            If creatorEl IsNot Nothing Then creator = creatorEl.Value.Trim()
            Dim lmbEl = coreDoc.Root.Element(NsCp + "lastModifiedBy")
            If lmbEl IsNot Nothing Then lastModifiedBy = lmbEl.Value.Trim()
        End If
        If creator <> "" OrElse lastModifiedBy <> "" Then
            Add(report, "個人情報", "ブック全体", "作成者情報", options.PersonalInfoSeverity,
                "ドキュメントのプロパティに作成者情報が入っています(値は表示しません)",
                "ファイル>情報>ドキュメント検査で個人情報を削除できます")
        Else
            Add(report, "個人情報", "ブック全体", "作成者情報", CheckSeverity.Ok,
                "作成者情報は入っていません", "")
        End If

        If hyperlinkCount > 0 Then
            Add(report, "残り物", "ブック全体", "ハイパーリンク", CheckSeverity.Warn,
                "ハイパーリンクが " & hyperlinkCount & "件あります",
                "社内サーバー等、提出先で開けないリンク先がないか確認してください")
        End If
        If mergedCount > 0 Then
            Add(report, "見た目", "ブック全体", "結合セル", CheckSeverity.Ok,
                "結合セルは " & mergedCount & "件です(並べ替え・集計で崩れる場合があります)", "")
        End If
    End Sub

    Private Function ExternalFileName(target As String) As String
        Dim value = target.Replace("\"c, "/"c)
        Dim slash = value.LastIndexOf("/"c)
        If slash >= 0 Then value = value.Substring(slash + 1)
        Return Uri.UnescapeDataString(value)
    End Function

    Private Function HasExternalReference(formula As String, sheetIndex As Integer, names As List(Of XElement),
                                          targets As List(Of String), visited As HashSet(Of String),
                                          foundTargets As List(Of String)) As Boolean
        ' 文字列リテラル中の角括弧は参照ではない。
        Dim expression = Regex.Replace(formula, """(?:""""|[^""])*""", " ")
        Dim found = False
        For Each match As Match In Regex.Matches(expression, "\[([^\[\]]+)\](?=[^!+*/^&=(),]*!)|\[(\d+)\](?=[^\W\d])")
            found = True
            Dim book = If(match.Groups(1).Success, match.Groups(1).Value, match.Groups(2).Value)
            Dim index As Integer
            If Integer.TryParse(book, index) Then
                If index > 0 AndAlso index <= targets.Count AndAlso targets(index - 1) <> "" Then
                    foundTargets.Add(targets(index - 1))
                End If
            Else
                foundTargets.Add(ExternalFileName(book))
            End If
        Next
        For Each dn In names
            Dim name = Attr(dn, "name")
            Dim localId As Integer
            Dim localText = Attr(dn, "localSheetId")
            If localText <> "" AndAlso (Not Integer.TryParse(localText, localId) OrElse localId <> sheetIndex) Then Continue For
            If name = "" OrElse visited.Contains(name) Then Continue For
            If Not Regex.IsMatch(expression, "(?<![A-Za-z0-9_.])" & Regex.Escape(name) & "(?![A-Za-z0-9_.])", RegexOptions.IgnoreCase) Then Continue For
            visited.Add(name)
            If HasExternalReference(dn.Value, sheetIndex, names, targets, visited, foundTargets) Then found = True
        Next
        Return found
    End Function

    Private Sub CheckPrintSettings(report As InspectionReport, root As XElement, sheet As SheetInfo,
                                   hasPrintArea As Boolean, hasPrintTitles As Boolean,
                                   options As InspectionOptions)
        Dim missing As New List(Of String)()
        Dim pageSetup = root.Element(NsMain + "pageSetup")
        If pageSetup Is Nothing Then
            Add(report, "印刷設定", sheet.Name, "印刷設定", options.PrintMissingSeverity,
                "ページ設定(用紙・向き等)が保存されていません",
                "ページレイアウトで用紙サイズ・向き・余白を設定して保存してください")
            Return
        End If
        If Attr(pageSetup, "paperSize") = "" Then missing.Add("用紙サイズ")
        If Attr(pageSetup, "orientation") = "" Then missing.Add("用紙の向き")
        Dim sheetPr = root.Element(NsMain + "sheetPr")
        Dim pageSetUpPr = If(sheetPr Is Nothing, Nothing, sheetPr.Element(NsMain + "pageSetUpPr"))
        Dim fitToPage = pageSetUpPr IsNot Nothing AndAlso Attr(pageSetUpPr, "fitToPage") = "1"
        If Not fitToPage AndAlso Attr(pageSetup, "scale") = "" Then missing.Add("拡大縮小/ページ数に合わせる")
        If root.Element(NsMain + "pageMargins") Is Nothing Then missing.Add("余白")
        If Not hasPrintArea Then missing.Add("印刷範囲")
        If Not hasPrintTitles Then missing.Add("印刷タイトル(見出し行の繰り返し)")
        Dim headerFooter = root.Element(NsMain + "headerFooter")
        Dim hasHeaderFooter = False
        If headerFooter IsNot Nothing Then
            For Each el In headerFooter.Elements()
                If el.Value.Trim() <> "" Then hasHeaderFooter = True
            Next
        End If
        If Not hasHeaderFooter Then missing.Add("ヘッダー/フッター")

        If missing.Count = 0 Then
            Add(report, "印刷設定", sheet.Name, "印刷設定", CheckSeverity.Ok,
                "用紙・向き・余白・印刷範囲・印刷タイトル・ヘッダー/フッターが設定されています", "")
        Else
            Add(report, "印刷設定", sheet.Name, "印刷設定", CheckSeverity.Warn,
                "未設定の項目: " & String.Join("、", missing),
                "ページレイアウトで設定し、印刷プレビューで確認してください")
        End If
    End Sub

    Private Sub CheckNotation(report As InspectionReport, text As String, options As InspectionOptions)
        Dim foundAny = False
        For Each group In options.NotationGroups
            Dim counts = NotationDictionary.CountVariants(text, group)
            Dim present = counts.Where(Function(kv) kv.Value > 0).ToList()
            If present.Count >= 2 Then
                foundAny = True
                Dim detail = String.Join(" / ", present.Select(Function(kv) kv.Key & " " & kv.Value & "件"))
                Add(report, "表記ゆれ", "ブック全体", "表記ゆれ: " & group(0) & "系",
                    options.NotationSeverity,
                    "同じ意味の表記が混在しています: " & detail,
                    "どちらか一方に統一してください(検索と置換が便利です)")
            End If
        Next
        If Not foundAny Then
            Add(report, "表記ゆれ", "ブック全体", "表記ゆれ", CheckSeverity.Ok,
                "辞書にある表記ゆれは見つかりませんでした", "")
        End If

        Dim fullWidthCount = text.Count(Function(ch) (ch >= "Ａ"c AndAlso ch <= "Ｚ"c) OrElse
                                                     (ch >= "ａ"c AndAlso ch <= "ｚ"c) OrElse
                                                     (ch >= "０"c AndAlso ch <= "９"c))
        If fullWidthCount > 0 Then
            Add(report, "表記ゆれ", "ブック全体", "全角英数字", CheckSeverity.Warn,
                "全角の英数字が " & fullWidthCount & "文字あります",
                "半角に統一すると検索・集計のずれを防げます")
        End If
        Dim halfKanaCount = text.Count(Function(ch) ch >= "ｱ"c AndAlso ch <= "ﾝ"c)
        If halfKanaCount > 0 Then
            Add(report, "表記ゆれ", "ブック全体", "半角カタカナ", CheckSeverity.Warn,
                "半角カタカナが " & halfKanaCount & "文字あります",
                "全角カタカナに統一してください")
        End If
    End Sub

    ' セルの表示値(共有文字列・inlineStr・数式の計算済み値・数式そのものの順で解決する)。
    Private Function GetCellDisplayValue(c As XElement, cellType As String, vEl As XElement,
                                         fEl As XElement, sharedStrings As List(Of String)) As String
        If cellType = "inlineStr" Then
            Return String.Concat(c.Descendants(NsMain + "t").Select(Function(t) t.Value))
        End If
        If cellType = "s" AndAlso vEl IsNot Nothing Then
            Dim idx As Integer
            If Integer.TryParse(vEl.Value, idx) AndAlso idx >= 0 AndAlso idx < sharedStrings.Count Then
                Return sharedStrings(idx)
            End If
            Return ""
        End If
        If vEl IsNot Nothing AndAlso vEl.Value <> "" Then Return vEl.Value
        If fEl IsNot Nothing AndAlso fEl.Value <> "" Then Return "=" & fEl.Value
        Return ""
    End Function

    ' レポート用に内容を短く要約する(改行は空白にし、30文字で切る)。
    Private Function SummarizeValue(value As String) As String
        Dim s = value.Replace(vbCr, " ").Replace(vbLf, " ").Trim()
        If s.Length > 30 Then Return s.Substring(0, 30) & "…"
        Return s
    End Function

    Private Function IsHiddenColumn(cellRef As String, ranges As List(Of Tuple(Of Integer, Integer))) As Boolean
        If ranges.Count = 0 OrElse cellRef = "" Then Return False
        Dim colNum = 0
        For Each ch In cellRef
            If ch >= "A"c AndAlso ch <= "Z"c Then
                colNum = colNum * 26 + (AscW(ch) - AscW("A"c) + 1)
            ElseIf ch >= "a"c AndAlso ch <= "z"c Then
                colNum = colNum * 26 + (AscW(ch) - AscW("a"c) + 1)
            Else
                Exit For
            End If
        Next
        If colNum = 0 Then Return False
        For Each range In ranges
            If colNum >= range.Item1 AndAlso colNum <= range.Item2 Then Return True
        Next
        Return False
    End Function

    Private Function IsDefaultSheetName(name As String) As Boolean
        If Not name.StartsWith("Sheet", StringComparison.OrdinalIgnoreCase) Then Return False
        Dim rest = name.Substring(5)
        Dim n As Integer
        Return Integer.TryParse(rest, n)
    End Function

    Private Function LoadXml(entries As Dictionary(Of String, ZipArchiveEntry), part As String) As XDocument
        Dim entry As ZipArchiveEntry = Nothing
        If Not entries.TryGetValue(part, entry) Then Return Nothing
        Try
            Using stream = entry.Open()
                Return XDocument.Load(stream)
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    Private Function LoadRels(entries As Dictionary(Of String, ZipArchiveEntry),
                              part As String) As Dictionary(Of String, String)
        Dim result As New Dictionary(Of String, String)()
        Dim doc = LoadXml(entries, part)
        If doc Is Nothing Then Return result
        For Each rel In doc.Root.Elements(NsRel + "Relationship")
            Dim id = Attr(rel, "Id")
            Dim target = Attr(rel, "Target")
            If id <> "" Then result(id) = target
        Next
        Return result
    End Function

    Private Function NormalizePart(baseDir As String, target As String) As String
        Dim t = target.Replace("\"c, "/"c)
        If t.StartsWith("/") Then Return t.TrimStart("/"c)
        If t.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) Then Return t
        Return baseDir & "/" & t
    End Function

    Private Function Attr(el As XElement, name As XName) As String
        Dim a = el.Attribute(name)
        Return If(a Is Nothing, "", a.Value)
    End Function

    Private Function Attr(el As XElement, name As String) As String
        Dim a = el.Attribute(name)
        Return If(a Is Nothing, "", a.Value)
    End Function

    Private Sub Add(report As InspectionReport, category As String, target As String, title As String,
                    severity As CheckSeverity, detail As String, fix As String)
        report.Items.Add(New CheckItem() With {
            .Category = category, .Target = target, .Title = title,
            .Severity = severity, .Detail = detail, .Fix = fix})
    End Sub
End Module
