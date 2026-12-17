Imports System.Collections.Generic
Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

' Excel提出前点検工房(無料版) メイン画面。
' 単一xlsxを読み取り専用で点検し、○△×+直し方を画面レポートで表示する。
Public Class MainForm
    Inherits Form

    Private ReadOnly _pathBox As New TextBox()
    Private ReadOnly _summary As New Label()
    Private ReadOnly _grid As New DataGridView()

    Public Sub New()
        Text = "Excel提出前点検工房 (無料版)"
        Size = New Size(980, 640)
        MinimumSize = New Size(760, 480)
        Font = New Font("Yu Gothic UI", 10.0F)
        AllowDrop = True

        Dim topPanel As New Panel() With {.Dock = DockStyle.Top, .Size = New Size(964, 92)}
        Dim caption As New Label() With {
            .Text = "提出前のExcelファイル(.xlsx)を選ぶか、ここへドラッグ&ドロップしてください。" &
                    "ファイルは読み取り専用で点検し、変更しません。",
            .Location = New Point(12, 10), .AutoSize = True}
        _pathBox.Location = New Point(12, 38)
        _pathBox.Width = 700
        _pathBox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Dim browseButton As New Button() With {.Text = "ファイルを選ぶ", .Location = New Point(722, 36),
                                               .Width = 110, .Height = 30,
                                               .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler browseButton.Click, AddressOf OnBrowse
        Dim inspectButton As New Button() With {.Text = "点検する", .Location = New Point(842, 36),
                                                .Width = 110, .Height = 30,
                                                .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler inspectButton.Click, AddressOf OnInspect
        _summary.Location = New Point(12, 70)
        _summary.AutoSize = True
        _summary.Text = "まだ点検していません。"
        topPanel.Controls.AddRange({caption, _pathBox, browseButton, inspectButton, _summary})
        browseButton.BringToFront()
        inspectButton.BringToFront()

        SetupGrid(_grid)
        Controls.Add(_grid)
        Controls.Add(topPanel)

        AddHandler DragEnter, Sub(sender, e)
                                  If e.Data.GetDataPresent(DataFormats.FileDrop) Then
                                      e.Effect = DragDropEffects.Copy
                                  End If
                              End Sub
        AddHandler DragDrop, Sub(sender, e)
                                 Dim files = CType(e.Data.GetData(DataFormats.FileDrop), String())
                                 If files IsNot Nothing AndAlso files.Length > 0 Then
                                     _pathBox.Text = files(0)
                                     RunInspection(files(0))
                                 End If
                             End Sub
    End Sub

    Public Shared Sub SetupGrid(grid As DataGridView)
        grid.Dock = DockStyle.Fill
        grid.ReadOnly = True
        grid.AllowUserToAddRows = False
        grid.AllowUserToDeleteRows = False
        grid.RowHeadersVisible = False
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        grid.Columns.Add("mark", "判定")
        grid.Columns.Add("category", "分類")
        grid.Columns.Add("target", "対象")
        grid.Columns.Add("title", "項目")
        grid.Columns.Add("detail", "詳細")
        grid.Columns.Add("fix", "直し方")
        grid.Columns(0).Width = 48
        grid.Columns(1).Width = 90
        grid.Columns(2).Width = 130
        grid.Columns(3).Width = 170
        grid.Columns(4).Width = 300
        grid.Columns(5).Width = 300
    End Sub

    Public Shared Sub ShowReports(grid As DataGridView, reports As List(Of InspectionReport),
                                  showFileName As Boolean)
        grid.Rows.Clear()
        For Each report In reports
            For Each item In report.Items
                Dim target = If(showFileName, report.FileName & " / " & item.Target, item.Target)
                Dim rowIndex = grid.Rows.Add(item.Mark, item.Category, target,
                                             item.Title, item.Detail, item.Fix)
                Dim row = grid.Rows(rowIndex)
                row.Cells(0).Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                row.Cells(0).Style.Font = New Font(grid.Font, FontStyle.Bold)
                Select Case item.Severity
                    Case CheckSeverity.Ng
                        row.DefaultCellStyle.BackColor = Color.FromArgb(253, 232, 232)
                    Case CheckSeverity.Warn
                        row.DefaultCellStyle.BackColor = Color.FromArgb(255, 248, 220)
                    Case Else
                        row.DefaultCellStyle.BackColor = Color.White
                End Select
            Next
        Next
    End Sub

    Private Sub OnBrowse(sender As Object, e As EventArgs)
        Using dialog As New OpenFileDialog()
            dialog.Filter = "Excelファイル (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|すべてのファイル (*.*)|*.*"
            dialog.Title = "点検するExcelファイルを選んでください"
            If dialog.ShowDialog() = DialogResult.OK Then
                _pathBox.Text = dialog.FileName
                RunInspection(dialog.FileName)
            End If
        End Using
    End Sub

    Private Sub OnInspect(sender As Object, e As EventArgs)
        Dim path = _pathBox.Text.Trim()
        If path = "" Then
            MessageBox.Show("先にExcelファイルを選んでください。", Text,
                            MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        RunInspection(path)
    End Sub

    Private Sub RunInspection(path As String)
        Dim report = XlsxInspector.Inspect(path, New InspectionOptions())
        ShowReports(_grid, New List(Of InspectionReport)({report}), False)
        _grid.ClearSelection()
        _grid.CurrentCell = Nothing
        _summary.Text = SummaryText(report)
    End Sub

    Public Shared Function SummaryText(report As InspectionReport) As String
        Return report.FileName & " : 総合 " & report.OverallMark &
               " (○" & report.OkCount & "件 / △" & report.WarnCount &
               "件 / ×" & report.NgCount & "件)"
    End Function

    ' 商品画像用のデモ表示(汎用名・ダミーデータのみ)。
    Public Sub LoadDemo()
        _pathBox.Text = "提出用_請求書.xlsx"
        Dim report As New InspectionReport() With {.FileName = "提出用_請求書.xlsx"}
        report.Items.Add(DemoItem(CheckSeverity.Ok, "印刷設定", "請求書", "印刷設定",
                                  "用紙・向き・余白・印刷範囲・印刷タイトル・ヘッダー/フッターが設定されています", ""))
        report.Items.Add(DemoItem(CheckSeverity.Ng, "外部リンク", "ブック全体", "外部リンク",
                                  "他のブックへの外部リンクがあります: 集計用ブック.xlsx",
                                  "値貼り付け等で切り離してください"))
        report.Items.Add(DemoItem(CheckSeverity.Warn, "表記ゆれ", "ブック全体", "表記ゆれ: サーバー系",
                                  "同じ意味の表記が混在しています: サーバー 3件 / サーバ 1件",
                                  "どちらか一方に統一してください"))
        report.Items.Add(DemoItem(CheckSeverity.Warn, "シート構成", "ブック全体", "非表示シート",
                                  "非表示のシートがあります: 作業用",
                                  "不要なら削除してください"))
        report.Items.Add(DemoItem(CheckSeverity.Ok, "エラー", "ブック全体", "エラー値",
                                  "エラー値(#DIV/0!等)のセルはありません", ""))
        ShowReports(_grid, New List(Of InspectionReport)({report}), False)
        _grid.ClearSelection()
        _grid.CurrentCell = Nothing
        _summary.Text = SummaryText(report)
    End Sub

    Private Function DemoItem(sev As CheckSeverity, category As String, target As String,
                              title As String, detail As String, fix As String) As CheckItem
        Return New CheckItem() With {.Severity = sev, .Category = category, .Target = target,
                                     .Title = title, .Detail = detail, .Fix = fix}
    End Function
End Class
