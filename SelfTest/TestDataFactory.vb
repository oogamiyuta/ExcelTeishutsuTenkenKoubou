Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Text

' selftest用のダミーxlsx生成。実ファイルは使わない。
Public Module TestDataFactory

    Private Const MainNs As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private Const RNs As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    Public Sub CreateGood(path As String)
        Dim parts As New Dictionary(Of String, String)()
        parts("[Content_Types].xml") = ContentTypes(False, False)
        parts("_rels/.rels") = RootRels()
        parts("xl/workbook.xml") =
            XmlDecl() & "<workbook xmlns=""" & MainNs & """ xmlns:r=""" & RNs & """>" &
            "<sheets><sheet name=""請求書"" sheetId=""1"" r:id=""rId1""/></sheets>" &
            "<definedNames>" &
            "<definedName name=""_xlnm.Print_Area"" localSheetId=""0"">請求書!$A$1:$D$20</definedName>" &
            "<definedName name=""_xlnm.Print_Titles"" localSheetId=""0"">請求書!$1:$1</definedName>" &
            "</definedNames></workbook>"
        parts("xl/_rels/workbook.xml.rels") = WorkbookRels(False)
        parts("xl/worksheets/sheet1.xml") =
            XmlDecl() & "<worksheet xmlns=""" & MainNs & """ xmlns:r=""" & RNs & """>" &
            "<sheetPr><pageSetUpPr fitToPage=""1""/></sheetPr>" &
            "<sheetViews><sheetView workbookViewId=""0""><selection activeCell=""A1"" sqref=""A1""/></sheetView></sheetViews>" &
            "<sheetData>" &
            "<row r=""1""><c r=""A1"" t=""s""><v>0</v></c><c r=""B1"" t=""s""><v>1</v></c></row>" &
            "<row r=""2""><c r=""A2"" t=""s""><v>2</v></c><c r=""B2""><v>1000</v></c>" &
            "<c r=""C2""><f>B2*2</f><v>2000</v></c></row>" &
            "</sheetData>" &
            "<pageSetup paperSize=""9"" orientation=""portrait"" fitToWidth=""1"" fitToHeight=""0""/>" &
            "<pageMargins left=""0.4"" right=""0.4"" top=""0.5"" bottom=""0.5"" header=""0.3"" footer=""0.3""/>" &
            "<headerFooter><oddHeader><![CDATA[&C請求書]]></oddHeader><oddFooter><![CDATA[&C&P / &N]]></oddFooter></headerFooter>" &
            "</worksheet>"
        parts("xl/sharedStrings.xml") = SharedStrings({"品目", "金額", "サーバー保守費"})
        parts("docProps/core.xml") = CoreProps("", "")
        WriteZip(path, parts, Nothing)
    End Sub

    Public Sub CreateBad(path As String)
        Dim parts As New Dictionary(Of String, String)()
        parts("[Content_Types].xml") = ContentTypes(True, True)
        parts("_rels/.rels") = RootRels()
        parts("xl/workbook.xml") =
            XmlDecl() & "<workbook xmlns=""" & MainNs & """ xmlns:r=""" & RNs & """>" &
            "<sheets>" &
            "<sheet name=""Sheet1"" sheetId=""1"" r:id=""rId1""/>" &
            "<sheet name=""作業用"" sheetId=""2"" state=""hidden"" r:id=""rId2""/>" &
            "<sheet name=""秘密"" sheetId=""3"" state=""veryHidden"" r:id=""rId3""/>" &
            "</sheets>" &
            "<definedNames><definedName name=""壊れた名前"">#REF!</definedName><definedName name=""外部金額"">[1]集計!$A$1</definedName></definedNames>" &
            "<externalReferences><externalReference r:id=""rId4""/></externalReferences>" &
            "</workbook>"
        parts("xl/_rels/workbook.xml.rels") = WorkbookRels(True)
        parts("xl/worksheets/sheet1.xml") =
            XmlDecl() & "<worksheet xmlns=""" & MainNs & """ xmlns:r=""" & RNs & """>" &
            "<sheetViews><sheetView workbookViewId=""0""><selection activeCell=""C5"" sqref=""C5""/></sheetView></sheetViews>" &
            "<cols><col min=""3"" max=""3"" hidden=""1""/></cols>" &
            "<sheetData>" &
            "<row r=""1""><c r=""A1"" t=""s""><v>0</v></c><c r=""B1"" t=""s""><v>1</v></c></row>" &
            "<row r=""2"" hidden=""1""><c r=""A2"" t=""s""><v>2</v></c></row>" &
            "<row r=""3""><c r=""A3"" t=""e""><v>#DIV/0!</v></c>" &
            "<c r=""B3""><f>#REF!+1</f><v>0</v></c>" &
            "<c r=""C3""><f>[1]集計!A1</f></c><c r=""D3"" t=""e""><f>1/0</f><v>#VALUE!</v></c>" &
            "<c r=""E3""><f>外部金額*2</f><v>1</v></c><c r=""F3""><f>SUM(Table1[金額])</f><v>1</v></c>" &
            "<c r=""G3""><f>' [別ブック.xlsx]集計'!A1</f><v>1</v></c></row>" &
            "</sheetData>" &
            "<autoFilter ref=""A1:B3""/>" &
            "</worksheet>"
        parts("xl/worksheets/sheet2.xml") = SimpleSheet("作業メモ")
        parts("xl/worksheets/sheet3.xml") = SimpleSheet("非公開メモ")
        parts("xl/sharedStrings.xml") = SharedStrings(
            {"サーバー費用", "サーバ費用", "ＡＢＣ商事 ｶﾀｶﾅ", "担当者メモ"})
        parts("xl/externalLinks/externalLink1.xml") =
            XmlDecl() & "<externalLink xmlns=""" & MainNs & """ xmlns:r=""" & RNs & """>" &
            "<externalBook r:id=""rId1""><sheetNames><sheetName val=""集計""/></sheetNames></externalBook></externalLink>"
        parts("xl/externalLinks/_rels/externalLink1.xml.rels") =
            XmlDecl() & "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
            "<Relationship Id=""rId1"" Type=""" & RNs & "/externalLinkPath"" Target=""集計用ブック.xlsx"" TargetMode=""External""/>" &
            "</Relationships>"
        parts("xl/comments1.xml") =
            XmlDecl() & "<comments xmlns=""" & MainNs & """><authors><author>担当</author></authors>" &
            "<commentList><comment ref=""A1"" authorId=""0""><text><t>要確認</t></text></comment></commentList></comments>"
        parts("docProps/core.xml") = CoreProps("作成者サンプル", "更新者サンプル")
        Dim binaries As New Dictionary(Of String, Byte())()
        binaries("xl/vbaProject.bin") = Encoding.ASCII.GetBytes("dummy-vba")
        WriteZip(path, parts, binaries)
    End Sub

    Public Sub CreateBroken(path As String)
        File.WriteAllText(path, "これはxlsxではありません", New UTF8Encoding(False))
    End Sub

    Private Function XmlDecl() As String
        Return "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & vbLf
    End Function

    Private Function ContentTypes(withExternal As Boolean, withComments As Boolean) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlDecl())
        sb.Append("<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">")
        sb.Append("<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>")
        sb.Append("<Default Extension=""xml"" ContentType=""application/xml""/>")
        sb.Append("<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>")
        sb.Append("</Types>")
        Return sb.ToString()
    End Function

    Private Function RootRels() As String
        Return XmlDecl() &
            "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
            "<Relationship Id=""rId1"" Type=""" & RNs & "/officeDocument"" Target=""xl/workbook.xml""/>" &
            "</Relationships>"
    End Function

    Private Function WorkbookRels(bad As Boolean) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlDecl())
        sb.Append("<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">")
        sb.Append("<Relationship Id=""rId1"" Type=""" & RNs & "/worksheet"" Target=""worksheets/sheet1.xml""/>")
        If bad Then
            sb.Append("<Relationship Id=""rId2"" Type=""" & RNs & "/worksheet"" Target=""worksheets/sheet2.xml""/>")
            sb.Append("<Relationship Id=""rId3"" Type=""" & RNs & "/worksheet"" Target=""worksheets/sheet3.xml""/>")
            sb.Append("<Relationship Id=""rId4"" Type=""" & RNs & "/externalLink"" Target=""externalLinks/externalLink1.xml""/>")
        End If
        sb.Append("</Relationships>")
        Return sb.ToString()
    End Function

    Private Function SharedStrings(values As String()) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlDecl())
        sb.Append("<sst xmlns=""" & MainNs & """ count=""" & values.Length & """ uniqueCount=""" & values.Length & """>")
        For Each value In values
            sb.Append("<si><t>").Append(EscapeXml(value)).Append("</t></si>")
        Next
        sb.Append("</sst>")
        Return sb.ToString()
    End Function

    Private Function SimpleSheet(text As String) As String
        Return XmlDecl() & "<worksheet xmlns=""" & MainNs & """>" &
            "<sheetData><row r=""1""><c r=""A1"" t=""inlineStr""><is><t>" & EscapeXml(text) &
            "</t></is></c></row></sheetData></worksheet>"
    End Function

    Private Function CoreProps(creator As String, lastModifiedBy As String) As String
        Return XmlDecl() &
            "<cp:coreProperties xmlns:cp=""http://schemas.openxmlformats.org/package/2006/metadata/core-properties"" " &
            "xmlns:dc=""http://purl.org/dc/elements/1.1/"">" &
            "<dc:creator>" & EscapeXml(creator) & "</dc:creator>" &
            "<cp:lastModifiedBy>" & EscapeXml(lastModifiedBy) & "</cp:lastModifiedBy>" &
            "</cp:coreProperties>"
    End Function

    Private Function EscapeXml(text As String) As String
        Return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
    End Function

    Private Sub WriteZip(path As String, parts As Dictionary(Of String, String),
                         binaries As Dictionary(Of String, Byte()))
        Dim dir = IO.Path.GetDirectoryName(path)
        If dir <> "" Then Directory.CreateDirectory(dir)
        If File.Exists(path) Then File.Delete(path)
        Using fs As New FileStream(path, FileMode.CreateNew, FileAccess.Write)
            Using zip As New ZipArchive(fs, ZipArchiveMode.Create)
                For Each kv In parts
                    Dim entry = zip.CreateEntry(kv.Key)
                    Using writer As New StreamWriter(entry.Open(), New UTF8Encoding(False))
                        writer.Write(kv.Value)
                    End Using
                Next
                If binaries IsNot Nothing Then
                    For Each kv In binaries
                        Dim entry = zip.CreateEntry(kv.Key)
                        Using stream = entry.Open()
                            stream.Write(kv.Value, 0, kv.Value.Length)
                        End Using
                    Next
                End If
            End Using
        End Using
    End Sub
End Module
