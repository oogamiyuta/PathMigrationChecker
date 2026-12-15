Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text

''' <summary>
''' 移行後のフルパスで点検する本体。読み取り専用で、ファイルは変更しない。
''' 基準: Windows 260文字 / Excel 218文字 / Synology 名前255バイト(UTF-8)。
''' ほかに予約名、末尾の空白・ピリオド、使用できない文字、
''' 全角半角・Unicode正規化・大文字小文字の違いによる衝突、深すぎる階層を見る。
''' </summary>
Public Module PathChecker

    Private ReadOnly ReservedBaseNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
        "CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$",
        "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"}

    Private ReadOnly InvalidChars As Char() = {"<"c, ">"c, ":"c, """"c, "|"c, "?"c, "*"c}

    ''' <summary>移行先パスの表記をそろえる(末尾の区切りを外す。ドライブ直下は残す)。</summary>
    Public Function NormalizeDestinationRoot(destinationRoot As String) As String
        If destinationRoot Is Nothing Then Return ""
        Dim s = destinationRoot.Trim().Replace("/"c, "\"c)
        While s.Length > 3 AndAlso s.EndsWith("\")
            s = s.Substring(0, s.Length - 1)
        End While
        Return s
    End Function

    ''' <summary>移行先ルート + 相対パスで、移行後のフルパスを作る(実在しなくてよい)。</summary>
    Public Function CombineDestination(destinationRoot As String, relativePath As String) As String
        Dim root = NormalizeDestinationRoot(destinationRoot)
        Dim rel = If(relativePath, "").Replace("/"c, "\"c).TrimStart("\"c)
        If root = "" Then Return rel
        If rel = "" Then Return root
        If root.EndsWith("\") Then Return root & rel
        Return root & "\" & rel
    End Function

    Public Function Utf8ByteCount(text As String) As Integer
        If String.IsNullOrEmpty(text) Then Return 0
        Return Encoding.UTF8.GetByteCount(text)
    End Function

    ''' <summary>CON、aux.txt、COM1 のような予約名かどうか(拡張子・末尾空白は無視して判定)。</summary>
    Public Function IsReservedName(name As String) As Boolean
        If String.IsNullOrEmpty(name) Then Return False
        Dim trimmed = name.TrimEnd(" "c, "."c)
        Dim dot = trimmed.IndexOf("."c)
        Dim baseName = If(dot >= 0, trimmed.Substring(0, dot), trimmed)
        Return ReservedBaseNames.Contains(baseName.TrimEnd(" "c))
    End Function

    Public Function HasTrailingSpaceOrDot(name As String) As Boolean
        Return Not String.IsNullOrEmpty(name) AndAlso
               (name.EndsWith(" ") OrElse name.EndsWith("."))
    End Function

    Public Function FindInvalidCharacters(name As String) As String
        If String.IsNullOrEmpty(name) Then Return ""
        Dim found As New List(Of Char)
        For Each ch In name
            If (InvalidChars.Contains(ch) OrElse Char.IsControl(ch)) AndAlso Not found.Contains(ch) Then
                found.Add(ch)
            End If
        Next
        Return New String(found.ToArray())
    End Function

    ''' <summary>
    ''' 衝突判定用のキー。全角半角(FormKC)、NFC/NFDの違い(FormC)、
    ''' 大文字小文字、末尾の空白・ピリオドを吸収する。
    ''' 例: 「ＡＢＣ.txt」と「ABC.txt」、「が」と「か+濁点」は同じキーになる。
    ''' </summary>
    Public Function CollisionKey(name As String) As String
        If name Is Nothing Then Return ""
        Dim kc = name.Normalize(NormalizationForm.FormKC)
        Dim c = kc.Normalize(NormalizationForm.FormC)
        Return c.TrimEnd(" "c, "."c).ToLowerInvariant()
    End Function

    ''' <summary>名前を最大文字数まで切り詰める(サロゲートペアを割らない)。</summary>
    Public Function TruncateName(name As String, maxLength As Integer) As String
        If name Is Nothing Then Return ""
        If maxLength < 1 Then maxLength = 1
        If name.Length <= maxLength Then Return name
        Dim cut = name.Substring(0, maxLength)
        If cut.Length > 0 AndAlso Char.IsHighSurrogate(cut(cut.Length - 1)) Then
            cut = cut.Substring(0, cut.Length - 1)
        End If
        cut = cut.TrimEnd(" "c, "."c)
        If cut = "" Then cut = "短縮"
        Return cut
    End Function

    ''' <summary>移行元フォルダを読み取り専用で列挙する(再解析ポイントは辿らない)。</summary>
    Public Function EnumerateEntries(sourceRoot As String,
                                     Optional errorMessages As List(Of String) = Nothing) As List(Of ScanEntry)
        Dim entries As New List(Of ScanEntry)
        If String.IsNullOrWhiteSpace(sourceRoot) OrElse Not Directory.Exists(sourceRoot) Then
            If errorMessages IsNot Nothing Then
                errorMessages.Add("移行元フォルダが見つかりません: " & If(sourceRoot, ""))
            End If
            Return entries
        End If

        Dim rootFull = Path.GetFullPath(sourceRoot).TrimEnd("\"c)
        Dim stack As New Stack(Of String)
        stack.Push(rootFull)
        While stack.Count > 0
            Dim current = stack.Pop()
            Dim children As String()
            Try
                children = Directory.GetFileSystemEntries(current)
            Catch ex As Exception
                If errorMessages IsNot Nothing Then
                    errorMessages.Add("読み取れませんでした: " & current & " (" & ex.Message & ")")
                End If
                Continue While
            End Try
            Array.Sort(children, StringComparer.OrdinalIgnoreCase)
            For Each child In children
                Dim isDir = Directory.Exists(child)
                Dim rel = child.Substring(rootFull.Length).TrimStart("\"c)
                entries.Add(New ScanEntry With {.RelativePath = rel, .IsDirectory = isDir})
                If isDir Then
                    Try
                        Dim attr = File.GetAttributes(child)
                        If (attr And FileAttributes.ReparsePoint) = 0 Then
                            stack.Push(child)
                        End If
                    Catch ex As Exception
                        If errorMessages IsNot Nothing Then
                            errorMessages.Add("属性を読み取れませんでした: " & child & " (" & ex.Message & ")")
                        End If
                    End Try
                End If
            Next
        End While
        entries.Sort(Function(a, b) StringComparer.OrdinalIgnoreCase.Compare(a.RelativePath, b.RelativePath))
        Return entries
    End Function

    ''' <summary>フォルダを点検する(無料版の基本動作)。</summary>
    Public Function ScanFolder(sourceRoot As String, destinationRoot As String,
                               Optional options As ScanOptions = Nothing) As ScanResult
        If options Is Nothing Then options = New ScanOptions()
        Dim errors As New List(Of String)
        Dim entries = EnumerateEntries(sourceRoot, errors)
        Dim result = ScanEntries(entries, destinationRoot, options)
        result.SourceRoot = If(sourceRoot, "")
        result.ErrorMessages.AddRange(errors)
        Return result
    End Function

    ''' <summary>
    ''' 相対パスの一覧を移行先パスで点検する。
    ''' 実ファイルが無くても使えるので、予約名などWindows上に作れない名前も判定できる。
    ''' </summary>
    Public Function ScanEntries(entries As IEnumerable(Of ScanEntry), destinationRoot As String,
                                Optional options As ScanOptions = Nothing) As ScanResult
        If options Is Nothing Then options = New ScanOptions()
        Dim result As New ScanResult With {
            .DestinationRoot = NormalizeDestinationRoot(destinationRoot),
            .ScannedAt = DateTime.Now}
        result.Entries.AddRange(entries)

        Dim seenNameIssues As New HashSet(Of String)(StringComparer.Ordinal)
        ' 衝突判定用: 親フォルダ + 正規化キー -> ノード一覧
        Dim nodes As New Dictionary(Of String, ScanEntry)(StringComparer.Ordinal)
        For Each entry In result.Entries
            Dim segments = entry.RelativePath.Split("\"c)
            Dim prefix = ""
            For i = 0 To segments.Length - 1
                prefix = If(i = 0, segments(i), prefix & "\" & segments(i))
                If Not nodes.ContainsKey(prefix) Then
                    nodes(prefix) = New ScanEntry With {
                        .RelativePath = prefix,
                        .IsDirectory = (i < segments.Length - 1) OrElse entry.IsDirectory}
                End If
            Next
        Next

        For Each entry In result.Entries
            Dim dest = CombineDestination(result.DestinationRoot, entry.RelativePath)
            If dest.Length > options.WindowsLimit Then
                result.Issues.Add(New PathIssue With {
                    .Kind = IssueKind.WindowsPathTooLong, .Severity = IssueSeverity.Error,
                    .RelativePath = entry.RelativePath, .DestinationPath = dest,
                    .IsDirectory = entry.IsDirectory,
                    .Measured = dest.Length, .Limit = options.WindowsLimit,
                    .Detail = $"移行後のパスが{dest.Length}文字で、Windowsの{options.WindowsLimit}文字を超えています({dest.Length - options.WindowsLimit}文字超過)。"})
            End If
            If dest.Length > options.ExcelLimit Then
                result.Issues.Add(New PathIssue With {
                    .Kind = IssueKind.ExcelPathTooLong, .Severity = IssueSeverity.Warning,
                    .RelativePath = entry.RelativePath, .DestinationPath = dest,
                    .IsDirectory = entry.IsDirectory,
                    .Measured = dest.Length, .Limit = options.ExcelLimit,
                    .Detail = $"移行後のパスが{dest.Length}文字で、Excelの{options.ExcelLimit}文字を超えています({dest.Length - options.ExcelLimit}文字超過)。Excelファイルを開けない場合があります。"})
            End If
            If entry.Depth > options.MaxDepth Then
                result.Issues.Add(New PathIssue With {
                    .Kind = IssueKind.TooDeep, .Severity = IssueSeverity.Warning,
                    .RelativePath = entry.RelativePath, .DestinationPath = dest,
                    .IsDirectory = entry.IsDirectory,
                    .Measured = entry.Depth, .Limit = options.MaxDepth,
                    .Detail = $"階層が{entry.Depth}段で、目安の{options.MaxDepth}段を超えています。"})
            End If
        Next

        ' 名前そのものの問題(各階層の名前ごとに1回だけ)
        For Each node In nodes.Values
            Dim name = node.Name
            Dim dest = CombineDestination(result.DestinationRoot, node.RelativePath)
            Dim bytes = Utf8ByteCount(name)
            If bytes > options.SynologyNameByteLimit Then
                AddNameIssue(result, seenNameIssues, IssueKind.SynologyNameTooLong, IssueSeverity.Error,
                             node, dest, bytes, options.SynologyNameByteLimit,
                             $"名前「{name}」はUTF-8で{bytes}バイトあり、Synologyの名前{options.SynologyNameByteLimit}バイトを超えています({bytes - options.SynologyNameByteLimit}バイト超過)。日本語は1文字3バイトです。")
            End If
            If IsReservedName(name) Then
                AddNameIssue(result, seenNameIssues, IssueKind.ReservedName, IssueSeverity.Error,
                             node, dest, name.Length, 0,
                             $"名前「{name}」はWindowsの予約名(CON、PRN、AUX、NUL、COM1-9、LPT1-9等)です。Windowsでは作成・コピーできません。")
            End If
            If HasTrailingSpaceOrDot(name) Then
                AddNameIssue(result, seenNameIssues, IssueKind.TrailingSpaceOrDot, IssueSeverity.Warning,
                             node, dest, name.Length, 0,
                             $"名前「{name}」の末尾に空白またはピリオドがあります。Windowsでは取り除かれて別名になったり、開けなくなったりします。")
            End If
            Dim invalid = FindInvalidCharacters(name)
            If invalid <> "" Then
                AddNameIssue(result, seenNameIssues, IssueKind.InvalidCharacter, IssueSeverity.Error,
                             node, dest, name.Length, 0,
                             $"名前「{name}」にWindowsで使えない文字「{invalid}」が含まれています。")
            End If
        Next

        ' 衝突: 同じ親の中で、正規化キーが同じなのに元の名前が違うもの
        Dim groups As New Dictionary(Of String, List(Of ScanEntry))(StringComparer.Ordinal)
        For Each node In nodes.Values
            Dim key = node.ParentRelativePath.ToLowerInvariant() & "|" & CollisionKey(node.Name)
            If Not groups.ContainsKey(key) Then groups(key) = New List(Of ScanEntry)
            groups(key).Add(node)
        Next
        For Each group In groups.Values
            Dim distinctNames = group.Select(Function(n) n.Name).Distinct(StringComparer.Ordinal).ToList()
            If distinctNames.Count < 2 Then Continue For
            Dim others = String.Join("、", distinctNames.Select(Function(n) "「" & n & "」"))
            For Each node In group
                result.Issues.Add(New PathIssue With {
                    .Kind = IssueKind.NameCollision, .Severity = IssueSeverity.Error,
                    .RelativePath = node.RelativePath,
                    .DestinationPath = CombineDestination(result.DestinationRoot, node.RelativePath),
                    .IsDirectory = node.IsDirectory,
                    .Measured = distinctNames.Count, .Limit = 1,
                    .Detail = $"同じフォルダ内の {others} は、全角半角・Unicode正規化(NFC/NFD等)・大文字小文字・末尾の空白/ピリオドの違いだけです。移行先では同じ名前として衝突し、上書きやコピー失敗の原因になります。"})
            Next
        Next

        result.Issues.Sort(Function(a, b)
                               Dim byKind = a.Kind.CompareTo(b.Kind)
                               If byKind <> 0 Then Return byKind
                               Return StringComparer.OrdinalIgnoreCase.Compare(a.RelativePath, b.RelativePath)
                           End Function)
        result.FolderImpacts = BuildFolderImpacts(result.Entries, result.DestinationRoot, options)
        Return result
    End Function

    Private Sub AddNameIssue(result As ScanResult, seen As HashSet(Of String),
                             kind As IssueKind, severity As IssueSeverity,
                             node As ScanEntry, dest As String,
                             measured As Integer, limit As Integer, detail As String)
        Dim key = kind.ToString() & "|" & node.RelativePath
        If Not seen.Add(key) Then Return
        result.Issues.Add(New PathIssue With {
            .Kind = kind, .Severity = severity,
            .RelativePath = node.RelativePath, .DestinationPath = dest,
            .IsDirectory = node.IsDirectory,
            .Measured = measured, .Limit = limit, .Detail = detail})
    End Sub

    ''' <summary>
    ''' どのフォルダ名を何文字短くすれば、260文字超過が何件直るかを試算する。
    ''' 短縮量は「そのフォルダ配下の最大超過」と「名前を1文字残して削れる量」の小さい方。
    ''' </summary>
    Public Function BuildFolderImpacts(entries As IEnumerable(Of ScanEntry), destinationRoot As String,
                                       Optional options As ScanOptions = Nothing) As List(Of FolderImpact)
        If options Is Nothing Then options = New ScanOptions()
        Dim destRoot = NormalizeDestinationRoot(destinationRoot)
        ' フォルダ相対パス -> 配下の超過一覧(Windows超過, Excel超過)
        Dim affected As New Dictionary(Of String, List(Of Integer()))(StringComparer.OrdinalIgnoreCase)
        For Each entry In entries
            Dim dest = CombineDestination(destRoot, entry.RelativePath)
            Dim winExcess = dest.Length - options.WindowsLimit
            If winExcess <= 0 Then Continue For
            Dim excelExcess = Math.Max(0, dest.Length - options.ExcelLimit)
            Dim segments = entry.RelativePath.Split("\"c)
            Dim folderCount = If(entry.IsDirectory, segments.Length, segments.Length - 1)
            Dim prefix = ""
            For i = 0 To folderCount - 1
                prefix = If(i = 0, segments(i), prefix & "\" & segments(i))
                If Not affected.ContainsKey(prefix) Then affected(prefix) = New List(Of Integer())
                affected(prefix).Add({winExcess, excelExcess})
            Next
        Next

        Dim impacts As New List(Of FolderImpact)
        For Each pair In affected
            Dim folderName = pair.Key.Split("\"c).Last()
            Dim maxExcess = pair.Value.Max(Function(v) v(0))
            Dim shortenBy = Math.Min(Math.Max(0, folderName.Length - 1), maxExcess)
            If shortenBy <= 0 Then Continue For
            Dim fixed = pair.Value.Where(Function(v) v(0) <= shortenBy).Count()
            Dim excelFixed = pair.Value.Where(Function(v) v(1) <= shortenBy).Count()
            impacts.Add(New FolderImpact With {
                .RelativeFolder = pair.Key, .FolderName = folderName,
                .AffectedCount = pair.Value.Count, .ShortenBy = shortenBy,
                .FixedCount = fixed, .ExcelFixedCount = excelFixed,
                .SuggestedName = TruncateName(folderName, folderName.Length - shortenBy)})
        Next
        impacts.Sort(Function(a, b)
                         Dim byFixed = b.FixedCount.CompareTo(a.FixedCount)
                         If byFixed <> 0 Then Return byFixed
                         Dim byAffected = b.AffectedCount.CompareTo(a.AffectedCount)
                         If byAffected <> 0 Then Return byAffected
                         Return StringComparer.OrdinalIgnoreCase.Compare(a.RelativeFolder, b.RelativeFolder)
                     End Function)
        Return impacts
    End Function
End Module
