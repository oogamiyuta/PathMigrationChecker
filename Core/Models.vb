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
    DestinationFreeSpaceInsufficient = 8  ' 移行先の空き容量不足
    Fat32FileTooLarge = 9    ' FAT32の1ファイル4GB制限超過
    DestinationCapacityUnknown = 10  ' 移行先の空き容量を確認できない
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
    ' 移行先の空き容量とFAT32の4GB制限も併せて点検する。
    Public Property CheckDestinationCapacity As Boolean = True
    ' 移行先ファイルシステムの指定。""=実在すれば自動判定、"FAT32"=FAT32として点検、
    ' "NONE"=FAT32制限を点検しない(未作成の予定パスでも指定できる)。
    Public Property DestinationFileSystemOverride As String = ""
    ' 空き容量の手動指定/検証用。設定すると実ドライブの空き容量より優先する。
    Public Property DestinationAvailableFreeOverride As Nullable(Of Long)
    ' FAT32の1ファイル上限(4GB-1バイト)。
    Public Property Fat32SingleFileLimit As Long = 4294967295L
End Class

''' <summary>走査で辿れなかった/辿らなかった項目(走査自体は継続する)。</summary>
Public Enum ScanSkipKind
    AccessDenied = 0
    ReparsePoint = 1
    ReadError = 2
End Enum

Public Class ScanSkip
    Public Property RelativePath As String = ""
    Public Property Kind As ScanSkipKind
    Public Property Detail As String = ""

    Public ReadOnly Property KindLabel As String
        Get
            Select Case Kind
                Case ScanSkipKind.AccessDenied : Return "アクセス拒否のためスキップ"
                Case ScanSkipKind.ReparsePoint : Return "ジャンクション/シンボリックリンクのため辿らない"
                Case Else : Return "読み取りエラーのためスキップ"
            End Select
        End Get
    End Property
End Class

''' <summary>移行先の空き容量の点検結果。</summary>
Public Class DestinationCapacity
    Public Property DestinationRoot As String = ""
    Public Property FileSystem As String = ""       ' 判定したファイルシステム(不明なら"")
    Public Property IsFat32 As Boolean
    Public Property AvailableFreeBytes As Nullable(Of Long)
    Public Property TotalBytes As Nullable(Of Long)
    Public Property RequiredBytes As Long            ' 移行対象ファイルの合計(サイズ取得分)
    Public Property UnknownSizeCount As Integer      ' サイズを取得できなかったファイル数

    Public ReadOnly Property IsKnown As Boolean
        Get
            Return AvailableFreeBytes.HasValue
        End Get
    End Property

    Public ReadOnly Property ShortageBytes As Long
        Get
            If Not AvailableFreeBytes.HasValue Then Return 0
            Return Math.Max(0L, RequiredBytes - AvailableFreeBytes.Value)
        End Get
    End Property

    Public ReadOnly Property IsSufficient As Boolean
        Get
            Return IsKnown AndAlso ShortageBytes = 0
        End Get
    End Property

    Public Function SummaryText() As String
        Dim fsText = If(FileSystem <> "", " (" & FileSystem & ")", "")
        If Not IsKnown Then
            Return $"移行先の空き容量は確認できませんでした{fsText}。必要容量は約{FormatBytes(RequiredBytes)}です。"
        End If
        If IsSufficient Then
            Return $"移行先の空き容量 {FormatBytes(AvailableFreeBytes.Value)}{fsText}、" &
                   $"必要容量 約{FormatBytes(RequiredBytes)}で足ります。"
        End If
        Return $"移行先の空き容量 {FormatBytes(AvailableFreeBytes.Value)}{fsText}に対し" &
               $"必要容量 約{FormatBytes(RequiredBytes)}で、約{FormatBytes(ShortageBytes)}不足します。"
    End Function

    Public Shared Function FormatBytes(bytes As Long) As String
        Dim units = {"B", "KB", "MB", "GB", "TB", "PB"}
        Dim value = CDbl(Math.Abs(bytes))
        Dim unit = 0
        While value >= 1024 AndAlso unit < units.Length - 1
            value /= 1024
            unit += 1
        End While
        Dim text = If(unit = 0, value.ToString("0"), value.ToString("0.00"))
        Return If(bytes < 0, "-", "") & text & units(unit)
    End Function
End Class

Public Class ScanEntry
    Public Property RelativePath As String = ""
    Public Property IsDirectory As Boolean
    ' ファイルサイズ(バイト)。フォルダや取得できない場合は-1。
    Public Property SizeBytes As Long = -1
    ' ジャンクション/シンボリックリンク等の再解析ポイントかどうか。
    Public Property IsReparsePoint As Boolean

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
                Case IssueKind.DestinationFreeSpaceInsufficient : Return "移行先の空き容量不足"
                Case IssueKind.Fat32FileTooLarge : Return "FAT32の4GB制限超過"
                Case IssueKind.DestinationCapacityUnknown : Return "移行先の空き容量を確認できない"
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
    ' アクセス拒否・ジャンクション等で辿らなかった項目(走査は継続した)。
    Public Property SkippedEntries As New List(Of ScanSkip)
    ' 移行先の空き容量の点検結果(未点検ならNothing)。
    Public Property Capacity As DestinationCapacity

    Public ReadOnly Property TotalFileBytes As Long
        Get
            Dim total As Long = 0
            For Each e In Entries
                If Not e.IsDirectory AndAlso e.SizeBytes > 0 Then total += e.SizeBytes
            Next
            Return total
        End Get
    End Property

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
               If(ErrorMessages.Count > 0, $"、読み取りエラー {ErrorMessages.Count}件", "") &
               If(SkippedEntries.Count > 0, $"、スキップ {SkippedEntries.Count}件", "") &
               If(Capacity IsNot Nothing, "。" & Capacity.SummaryText(), "")
    End Function
End Class
