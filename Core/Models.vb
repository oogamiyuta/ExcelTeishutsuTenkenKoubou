Imports System.Collections.Generic

' 点検判定。○=問題なし、△=提出前に確認、×=直してから提出。
Public Enum CheckSeverity
    Ok = 0
    Warn = 1
    Ng = 2
End Enum

Public Class CheckItem
    Public Property Category As String = ""
    Public Property Target As String = ""
    Public Property Title As String = ""
    Public Property Severity As CheckSeverity = CheckSeverity.Ok
    Public Property Detail As String = ""
    Public Property Fix As String = ""

    Public ReadOnly Property Mark As String
        Get
            Select Case Severity
                Case CheckSeverity.Ng
                    Return "×"
                Case CheckSeverity.Warn
                    Return "△"
                Case Else
                    Return "○"
            End Select
        End Get
    End Property
End Class

Public Class InspectionReport
    ' 表示・出力にはファイル名だけを使い、実パスは出さない。
    Public Property FileName As String = ""
    Public Property Items As New List(Of CheckItem)()

    Public ReadOnly Property OkCount As Integer
        Get
            Return CountOf(CheckSeverity.Ok)
        End Get
    End Property

    Public ReadOnly Property WarnCount As Integer
        Get
            Return CountOf(CheckSeverity.Warn)
        End Get
    End Property

    Public ReadOnly Property NgCount As Integer
        Get
            Return CountOf(CheckSeverity.Ng)
        End Get
    End Property

    Public ReadOnly Property Overall As CheckSeverity
        Get
            If NgCount > 0 Then Return CheckSeverity.Ng
            If WarnCount > 0 Then Return CheckSeverity.Warn
            Return CheckSeverity.Ok
        End Get
    End Property

    Public ReadOnly Property OverallMark As String
        Get
            Select Case Overall
                Case CheckSeverity.Ng
                    Return "×"
                Case CheckSeverity.Warn
                    Return "△"
                Case Else
                    Return "○"
            End Select
        End Get
    End Property

    Private Function CountOf(sev As CheckSeverity) As Integer
        Dim n = 0
        For Each item In Items
            If item.Severity = sev Then n += 1
        Next
        Return n
    End Function

    Public Function Find(category As String, titlePart As String) As CheckItem
        For Each item In Items
            If item.Category = category AndAlso item.Title.Contains(titlePart) Then Return item
        Next
        Return Nothing
    End Function
End Class

' 点検オプション。提出先プリセット(有料版)はこの判定の強さを切り替える。
Public Class InspectionOptions
    Public Property PresetName As String = "標準"
    Public Property ExternalLinkSeverity As CheckSeverity = CheckSeverity.Ng
    Public Property HiddenSheetSeverity As CheckSeverity = CheckSeverity.Warn
    Public Property NotationSeverity As CheckSeverity = CheckSeverity.Warn
    Public Property PersonalInfoSeverity As CheckSeverity = CheckSeverity.Warn
    Public Property PrintMissingSeverity As CheckSeverity = CheckSeverity.Ng
    Public Property MacroSeverity As CheckSeverity = CheckSeverity.Warn
    ' 表記ゆれグループ(1グループ=同じ意味の表記の集まり)。
    Public Property NotationGroups As List(Of List(Of String)) = NotationDictionary.DefaultGroups()
End Class
