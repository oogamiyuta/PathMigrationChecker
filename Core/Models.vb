Imports System.Collections.Generic

' 移行パス点検のデータモデル。
' 点検は読み取り専用で、移行元フォルダの中身を一切変更しない。

Public Enum IssueKind
    WindowsPathTooLong = 0   ' Windowsの260文字
    ExcelPathTooLong = 1     ' Excelの218文字
    SynologyNameTooLong = 2  ' Synologyの名前255バイト(UTF-8)
    ReservedName = 3         ' CON等の予約名
    TrailingSpaceOrDot = 4   ' 末尾の空白/ピリオド
    InvalidCharacter = 5     ' Windowsで使えない文字
    NameCollision = 6        ' 正規化・全角半角・大文字小文字で衝突
    TooDeep = 7              ' 深すぎる階層
End Enum

Public Enum IssueSeverity
    Warning = 0
    [Error] = 1
End Enum

Public Class ScanOptions
    Public Property WindowsLimit As Integer = 260
    Public Property ExcelLimit As Integer = 218
    Public Property SynologyNameByteLimit As Integer = 255
    Public Property MaxDepth As Integer = 10
End Class

Public Class ScanEntry
    Public Property RelativePath As String = ""
    Public Property IsDirectory As Boolean

    Public ReadOnly Property Name As String
        Get
            Dim idx = RelativePath.LastIndexOf("\"c)
            If idx < 0 Then Return RelativePath
            Return RelativePath.Substring(idx + 1)
        End Get
    End Property

    Public ReadOnly Property ParentRelativePath As String
        Get
            Dim idx = RelativePath.LastIndexOf("\"c)
            If idx < 0 Then Return ""
            Return RelativePath.Substring(0, idx)
        End Get
    End Property

    Public ReadOnly Property Depth As Integer
        Get
            If String.IsNullOrEmpty(RelativePath) Then Return 0
            Return RelativePath.Split("\"c).Length
        End Get
    End Property
End Class

Public Class PathIssue
    Public Property Kind As IssueKind
    Public Property Severity As IssueSeverity
    Public Property RelativePath As String = ""
    Public Property DestinationPath As String = ""
    Public Property IsDirectory As Boolean
    Public Property Measured As Integer
    Public Property Limit As Integer
    Public Property Detail As String = ""

    Public ReadOnly Property Excess As Integer
        Get
            Return Math.Max(0, Measured - Limit)
        End Get
    End Property

    Public ReadOnly Property KindLabel As String
        Get
            Select Case Kind
                Case IssueKind.WindowsPathTooLong : Return "Windows 260文字超過"
                Case IssueKind.ExcelPathTooLong : Return "Excel 218文字超過"
                Case IssueKind.SynologyNameTooLong : Return "Synology 名前255バイト超過"
                Case IssueKind.ReservedName : Return "予約名"
                Case IssueKind.TrailingSpaceOrDot : Return "末尾の空白/ピリオド"
                Case IssueKind.InvalidCharacter : Return "使用できない文字"
                Case IssueKind.NameCollision : Return "名前の衝突"
                Case IssueKind.TooDeep : Return "階層が深すぎる"
                Case Else : Return Kind.ToString()
            End Select
        End Get
    End Property

    Public ReadOnly Property SeverityLabel As String
        Get
            Return If(Severity = IssueSeverity.Error, "エラー", "注意")
        End Get
    End Property

    Public ReadOnly Property Key As String
        Get
            Return Kind.ToString() & "|" & RelativePath
        End Get
    End Property
End Class

''' <summary>
''' 「このフォルダ名を何文字短くすれば、何件の260文字超過が直るか」の試算。
''' </summary>
Public Class FolderImpact
    Public Property RelativeFolder As String = ""
    Public Property FolderName As String = ""
    Public Property AffectedCount As Integer      ' このフォルダ配下で260文字を超えている件数
    Public Property ShortenBy As Integer          ' 試算した短縮文字数
    Public Property FixedCount As Integer         ' その短縮で260文字以内に収まる件数
    Public Property ExcelFixedCount As Integer    ' その短縮で218文字以内に収まる件数
    Public Property SuggestedName As String = ""  ' 短縮後の名前の例

    Public ReadOnly Property RemainingCount As Integer
        Get
            Return AffectedCount - FixedCount
        End Get
    End Property
End Class

Public Class ScanResult
    Public Property SourceRoot As String = ""
    Public Property DestinationRoot As String = ""
    Public Property ScannedAt As DateTime = DateTime.Now
    Public Property Entries As New List(Of ScanEntry)
    Public Property Issues As New List(Of PathIssue)
    Public Property FolderImpacts As New List(Of FolderImpact)
    Public Property ErrorMessages As New List(Of String)

    Public Function CountOf(kind As IssueKind) As Integer
        Dim n = 0
        For Each issue In Issues
            If issue.Kind = kind Then n += 1
        Next
        Return n
    End Function

    Public ReadOnly Property ErrorCount As Integer
        Get
            Dim n = 0
            For Each issue In Issues
                If issue.Severity = IssueSeverity.Error Then n += 1
            Next
            Return n
        End Get
    End Property

    Public ReadOnly Property WarningCount As Integer
        Get
            Return Issues.Count - ErrorCount
        End Get
    End Property

    Public Function SummaryText() As String
        Return $"対象 {Entries.Count}件(ファイル {Entries.FindAll(Function(e) Not e.IsDirectory).Count}件 / " &
               $"フォルダ {Entries.FindAll(Function(e) e.IsDirectory).Count}件)、" &
               $"問題 {Issues.Count}件(エラー {ErrorCount}件 / 注意 {WarningCount}件)" &
               If(ErrorMessages.Count > 0, $"、読み取りエラー {ErrorMessages.Count}件", "")
    End Function
End Class
