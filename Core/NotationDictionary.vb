Imports System.Collections.Generic
Imports System.Text

' 表記ゆれ辞書。無料版は標準辞書、有料版はカスタム辞書の読み書きができる。
' カスタム辞書の書式: 1行1グループ、表記を「|」で区切る。#始まりはコメント。
Public Module NotationDictionary

    Public Function DefaultGroups() As List(Of List(Of String))
        Dim groups As New List(Of List(Of String))()
        Dim lines = {
            "サーバー|サーバ",
            "ユーザー|ユーザ",
            "プリンター|プリンタ",
            "コンピューター|コンピュータ",
            "フォルダー|フォルダ",
            "メールアドレス|Eメールアドレス|eメール",
            "株式会社|(株)|㈱",
            "有限会社|(有)",
            "売上|売上げ|売り上げ",
            "確認済み|確認済",
            "下さい|ください",
            "出来る|できる",
            "致します|いたします",
            "有難う|ありがとう",
            "宜しく|よろしく",
            "ホームページ|Webサイト|ウェブサイト",
            "ログイン|ログオン",
            "ファイル名|ファイル名称",
            "税込|税込み",
            "税別|税抜|税抜き",
            "合計|総計",
            "Tel|TEL",
            "No.|№|ナンバー"
        }
        For Each line In lines
            groups.Add(New List(Of String)(line.Split("|"c)))
        Next
        Return groups
    End Function

    Public Function Parse(text As String) As List(Of List(Of String))
        Dim groups As New List(Of List(Of String))()
        If String.IsNullOrEmpty(text) Then Return groups
        For Each rawLine In text.Replace(vbCrLf, vbLf).Split(vbLf)
            Dim line = rawLine.Trim()
            If line.Length = 0 OrElse line.StartsWith("#") Then Continue For
            Dim parts As New List(Of String)()
            For Each part In line.Split("|"c)
                Dim p = part.Trim()
                If p.Length > 0 AndAlso Not parts.Contains(p) Then parts.Add(p)
            Next
            If parts.Count >= 2 Then groups.Add(parts)
        Next
        Return groups
    End Function

    Public Function Serialize(groups As List(Of List(Of String))) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("# 表記ゆれ辞書: 1行1グループ、表記を「|」で区切ってください")
        For Each group In groups
            sb.AppendLine(String.Join("|", group))
        Next
        Return sb.ToString()
    End Function

    ' グループ内の各表記の出現数を数える。
    ' 「サーバー」が「サーバ」を含むような包含関係で誤検出しないよう、
    ' 長い表記から順に数えて、数えた部分を伏せ字に置き換える。
    Public Function CountVariants(text As String, group As List(Of String)) As Dictionary(Of String, Integer)
        Dim result As New Dictionary(Of String, Integer)()
        Dim work = If(text, "")
        Dim sorted As New List(Of String)(group)
        sorted.Sort(Function(a, b) b.Length.CompareTo(a.Length))
        For Each variantText In sorted
            Dim count = 0
            Dim idx = 0
            While idx <= work.Length - variantText.Length
                Dim found = work.IndexOf(variantText, idx, StringComparison.Ordinal)
                If found < 0 Then Exit While
                count += 1
                work = work.Substring(0, found) & New String(ChrW(0), variantText.Length) &
                       work.Substring(found + variantText.Length)
                idx = found + variantText.Length
            End While
            result(variantText) = count
        Next
        Return result
    End Function
End Module
