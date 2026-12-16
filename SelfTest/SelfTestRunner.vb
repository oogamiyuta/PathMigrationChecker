Imports System.Collections.Generic
Imports System.IO
Imports System.Text

''' <summary>
''' --selftest: 意図した出力を検証する自動テスト。
''' 架空パスと一時フォルダだけを使い、実ドライブは変更しない。
''' 全合格で終了コード0、レポートを出力フォルダに書く。
''' </summary>
Public Module SelfTestRunner

    Private _passed As Integer
    Private _failed As Integer
    Private ReadOnly _lines As New List(Of String)

    Private Sub Check(name As String, condition As Boolean, Optional detail As String = "")
        If condition Then
            _passed += 1
            _lines.Add("[合格] " & name)
        Else
            _failed += 1
            _lines.Add("[不合格] " & name & If(detail <> "", " -- " & detail, ""))
        End If
    End Sub

    Private Function Entry(rel As String, Optional isDir As Boolean = False) As ScanEntry
        Return New ScanEntry With {.RelativePath = rel, .IsDirectory = isDir}
    End Function

    Public Function Run(outputDir As String) As Integer
        _passed = 0
        _failed = 0
        _lines.Clear()
        Directory.CreateDirectory(outputDir)
        Dim work = Path.Combine(outputDir, "work")
        If Directory.Exists(work) Then Directory.Delete(work, True)
        Directory.CreateDirectory(work)

        ' --- 移行先パスの結合 ---
        Check("移行先結合(通常)", PathChecker.CombineDestination("D:\archive", "a\b.txt") = "D:\archive\a\b.txt")
        Check("移行先結合(末尾区切り)", PathChecker.CombineDestination("D:\archive\", "a.txt") = "D:\archive\a.txt")
        Check("移行先結合(UNC)", PathChecker.CombineDestination("\\server\share\dest", "a.txt") = "\\server\share\dest\a.txt")
        Check("移行先結合(ドライブ直下)", PathChecker.CombineDestination("E:\", "a.txt") = "E:\a.txt")

        ' --- 260 / 218 の境界 ---
        Dim destRoot = "D:\dest" ' 7文字、区切り1文字で相対パスは252文字でちょうど260
        Dim at260 = New String("a"c, 248) & ".txt" ' 252文字
        Dim over260 = New String("a"c, 249) & ".txt"
        Dim at218 = New String("b"c, 206) & ".txt" ' 相対210文字でちょうど218
        Dim over218 = New String("b"c, 207) & ".txt"
        Dim boundary = PathChecker.ScanEntries(
            {Entry(at260), Entry(over260), Entry(at218), Entry(over218)}, destRoot)
        Check("260文字ちょうどは超過でない",
              boundary.Issues.FindAll(Function(i) i.Kind = IssueKind.WindowsPathTooLong AndAlso i.RelativePath = at260).Count = 0)
        Check("261文字はWindows超過",
              boundary.Issues.FindAll(Function(i) i.Kind = IssueKind.WindowsPathTooLong AndAlso i.RelativePath = over260).Count = 1)
        Check("218文字ちょうどはExcel超過でない",
              boundary.Issues.FindAll(Function(i) i.Kind = IssueKind.ExcelPathTooLong AndAlso i.RelativePath = at218).Count = 0)
        Check("219文字はExcel超過",
              boundary.Issues.FindAll(Function(i) i.Kind = IssueKind.ExcelPathTooLong AndAlso i.RelativePath = over218).Count = 1)
        Check("260超過はExcel超過でもある",
              boundary.Issues.FindAll(Function(i) i.Kind = IssueKind.ExcelPathTooLong AndAlso i.RelativePath = over260).Count = 1)

        ' --- Synology 255バイト(日本語1文字=3バイト) ---
        Dim name85 = New String("あ"c, 85) ' 255バイト
        Dim name86 = New String("あ"c, 86) ' 258バイト
        Check("UTF-8バイト数(日本語85文字=255)", PathChecker.Utf8ByteCount(name85) = 255)
        Dim syno = PathChecker.ScanEntries({Entry(name85), Entry(name86)}, destRoot)
        Check("255バイトちょうどは超過でない",
              syno.CountOf(IssueKind.SynologyNameTooLong) = 1 AndAlso
              syno.Issues.Find(Function(i) i.Kind = IssueKind.SynologyNameTooLong).RelativePath = name86,
              "件数=" & syno.CountOf(IssueKind.SynologyNameTooLong))

        ' --- 予約名・末尾・使用できない文字 ---
        Check("予約名 CON", PathChecker.IsReservedName("CON"))
        Check("予約名 aux.txt", PathChecker.IsReservedName("aux.txt"))
        Check("予約名 COM1", PathChecker.IsReservedName("COM1"))
        Check("予約名でない CONSOLE", Not PathChecker.IsReservedName("CONSOLE"))
        Check("予約名でない COM10", Not PathChecker.IsReservedName("COM10.txt"))
        Dim names = PathChecker.ScanEntries(
            {Entry("CON.txt"), Entry("data "), Entry("memo."), Entry("bad:name.txt"),
             Entry("ok.txt")}, destRoot)
        Check("予約名を一覧化", names.CountOf(IssueKind.ReservedName) = 1)
        Check("末尾の空白/ピリオドを一覧化", names.CountOf(IssueKind.TrailingSpaceOrDot) = 2,
              "件数=" & names.CountOf(IssueKind.TrailingSpaceOrDot))
        Check("使用できない文字を一覧化", names.CountOf(IssueKind.InvalidCharacter) = 1)

        ' --- 衝突(全角半角・NFC/NFD・大文字小文字・末尾) ---
        Dim nfc = "が.txt".Normalize(NormalizationForm.FormC)
        Dim nfd = "が.txt".Normalize(NormalizationForm.FormD)
        Check("NFCとNFDは見た目が同じでも文字列が違う", nfc <> nfd)
        Dim collisions = PathChecker.ScanEntries(
            {Entry("ＡＢＣ.txt"), Entry("ABC.txt"),
             Entry(nfc), Entry(nfd),
             Entry("Report.txt"), Entry("report.txt"),
             Entry("unique.txt"),
             Entry("sub\ＡＢＣ.txt")}, destRoot)
        Check("衝突は6件(3組)", collisions.CountOf(IssueKind.NameCollision) = 6,
              "件数=" & collisions.CountOf(IssueKind.NameCollision))
        Check("別フォルダの同名は衝突でない",
              collisions.Issues.FindAll(Function(i) i.Kind = IssueKind.NameCollision AndAlso
                                        i.RelativePath.StartsWith("sub\")).Count = 0)
        Check("半角カナと全角カナの衝突キー一致",
              PathChecker.CollisionKey("ｶﾀｶﾅ.txt") = PathChecker.CollisionKey("カタカナ.txt"))

        ' --- 深すぎる階層 ---
        Dim deepRel = String.Join("\", EnumerableRepeat("d", 11)) & "\file.txt"
        Dim deep = PathChecker.ScanEntries({Entry(deepRel)}, destRoot,
                                           New ScanOptions With {.MaxDepth = 10})
        Check("深すぎる階層を一覧化", deep.CountOf(IssueKind.TooDeep) = 1)
        Dim shallow = PathChecker.ScanEntries({Entry("a\b\file.txt")}, destRoot)
        Check("浅い階層は問題なし", shallow.Issues.Count = 0)

        ' --- フォルダ短縮の試算 ---
        ' 長いフォルダ名(40文字)配下に、超過量の違うファイル3件
        Dim longFolder = New String("長"c, 40)
        Dim impactEntries = {
            Entry(longFolder, True),
            Entry(longFolder & "\" & New String("x"c, 215) & ".txt"),
            Entry(longFolder & "\" & New String("y"c, 230) & ".txt"),
            Entry(longFolder & "\short.txt")}
        Dim impactResult = PathChecker.ScanEntries(impactEntries, "\\server\share\archive\2026\backup")
        Check("短縮試算が作られる", impactResult.FolderImpacts.Count >= 1)
        If impactResult.FolderImpacts.Count >= 1 Then
            Dim top = impactResult.FolderImpacts(0)
            Check("短縮試算: 対象フォルダ", top.RelativeFolder = longFolder, top.RelativeFolder)
            Check("短縮試算: 配下の超過件数", top.AffectedCount >= 2, top.AffectedCount.ToString())
            Check("短縮試算: 直る件数が配下以下", top.FixedCount <= top.AffectedCount AndAlso top.FixedCount >= 1,
                  $"直る={top.FixedCount} 配下={top.AffectedCount}")
            Check("短縮試算: 短縮後の名前が短い", top.SuggestedName.Length = top.FolderName.Length - top.ShortenBy,
                  top.SuggestedName)
            Check("短縮試算: 残る件数の整合", top.RemainingCount = top.AffectedCount - top.FixedCount)
        End If

        ' --- CSV書き出し ---
        Dim csv = CsvExport.IssuesToCsv(names)
        Check("CSVにヘッダーと予約名が入る", csv.Contains("種類,深刻度") AndAlso csv.Contains("CON.txt"))
        Dim csvPath = Path.Combine(outputDir, "sample-issues.csv")
        CsvExport.WriteIssuesCsv(csvPath, names)
        Dim csvBytes = File.ReadAllBytes(csvPath)
        Check("CSVはUTF-8 BOM付き", csvBytes.Length > 3 AndAlso csvBytes(0) = &HEF AndAlso csvBytes(1) = &HBB)
        Dim impactCsv = CsvExport.FolderImpactsToCsv(impactResult)
        Check("短縮試算CSVにフォルダが入る", impactCsv.Contains(longFolder))

        ' --- 実フォルダの点検(一時フォルダのみ、読み取り専用) ---
        Dim source = Path.Combine(work, "source")
        Directory.CreateDirectory(Path.Combine(source, "写真", "2026年"))
        File.WriteAllText(Path.Combine(source, "写真", "2026年", "メモ.txt"), "sample")
        File.WriteAllText(Path.Combine(source, "ＡＢＣ.txt"), "a")
        File.WriteAllText(Path.Combine(source, "ABC.txt"), "b")
        Dim before = Directory.GetFileSystemEntries(source, "*", SearchOption.AllDirectories).Length
        Dim scanned = PathChecker.ScanFolder(source, "\\server\share\archive")
        Dim after = Directory.GetFileSystemEntries(source, "*", SearchOption.AllDirectories).Length
        Check("実フォルダ点検: 件数", scanned.Entries.Count = 5, scanned.Entries.Count.ToString())
        Check("実フォルダ点検: 全角半角の衝突を検出", scanned.CountOf(IssueKind.NameCollision) = 2)
        Check("点検は読み取り専用(件数が変わらない)", before = after)
        Check("移行先パスが組み立てられる",
              scanned.Issues.TrueForAll(Function(i) i.DestinationPath.StartsWith("\\server\share\archive\") OrElse
                                                    i.DestinationPath = "\\server\share\archive"))
        Dim missing = PathChecker.ScanFolder(Path.Combine(work, "存在しない"), destRoot)
        Check("存在しない移行元はエラーとして報告", missing.ErrorMessages.Count = 1 AndAlso missing.Entries.Count = 0)

        ' --- 移行先の空き容量とFAT32の4GB制限 ---
        Dim bigFile As New ScanEntry With {.RelativePath = "big.bin", .SizeBytes = 4294967296L}
        Dim fat32Edge As New ScanEntry With {.RelativePath = "edge.bin", .SizeBytes = 4294967295L}
        Dim smallFile As New ScanEntry With {.RelativePath = "small.txt", .SizeBytes = 100}
        Dim fat32Result = PathChecker.ScanEntries({bigFile, fat32Edge, smallFile}, destRoot,
            New ScanOptions With {.DestinationFileSystemOverride = "FAT32",
                                  .DestinationAvailableFreeOverride = 10000000000L})
        Check("FAT32: 4GB超過だけを検出(4GB-1は可)",
              fat32Result.CountOf(IssueKind.Fat32FileTooLarge) = 1 AndAlso
              fat32Result.Issues.Find(Function(i) i.Kind = IssueKind.Fat32FileTooLarge).RelativePath = "big.bin")
        Check("空き容量: 足りる場合は不足を出さない",
              fat32Result.CountOf(IssueKind.DestinationFreeSpaceInsufficient) = 0 AndAlso
              fat32Result.Capacity IsNot Nothing AndAlso fat32Result.Capacity.IsSufficient)
        Check("空き容量: 必要容量はファイル合計",
              fat32Result.Capacity.RequiredBytes = 4294967296L + 4294967295L + 100L,
              fat32Result.Capacity.RequiredBytes.ToString())
        Dim shortResult = PathChecker.ScanEntries({smallFile}, destRoot,
            New ScanOptions With {.DestinationAvailableFreeOverride = 50L})
        Check("空き容量: 不足を検出",
              shortResult.CountOf(IssueKind.DestinationFreeSpaceInsufficient) = 1 AndAlso
              shortResult.Capacity.ShortageBytes = 50L)
        Dim unknownResult = PathChecker.ScanEntries({smallFile}, destRoot,
            New ScanOptions With {.DestinationFileSystemOverride = "FAT32"})
        Check("空き容量: 確認できない場合は注意",
              unknownResult.CountOf(IssueKind.DestinationCapacityUnknown) = 1)
        Dim noFat32 = PathChecker.ScanEntries({bigFile}, destRoot,
            New ScanOptions With {.DestinationFileSystemOverride = "NONE",
                                  .DestinationAvailableFreeOverride = 10000000000L})
        Check("FAT32制限なし指定では4GB超過を出さない",
              noFat32.CountOf(IssueKind.Fat32FileTooLarge) = 0)
        Check("容量表示の整形", DestinationCapacity.FormatBytes(1536) = "1.50KB" AndAlso
              DestinationCapacity.FormatBytes(4294967295L).StartsWith("4.00GB"))

        ' --- アクセス拒否でも走査を継続(検証用listerで再現) ---
        Dim deniedRoot = Path.GetFullPath(Path.Combine(work, "denied-root"))
        Dim deniedErrors As New List(Of String)
        Dim deniedSkips As New List(Of ScanSkip)
        Dim lister As Func(Of String, String()) =
            Function(current)
                If current.EndsWith("locked") Then
                    Throw New UnauthorizedAccessException("アクセスが拒否されました(検証用)")
                End If
                If current = deniedRoot Then
                    Return {Path.Combine(deniedRoot, "locked") & "\",
                            Path.Combine(deniedRoot, "open") & "\",
                            Path.Combine(deniedRoot, "top.txt")}
                End If
                If current.EndsWith("open") Then
                    Return {Path.Combine(deniedRoot, "open", "inner.txt")}
                End If
                Return Array.Empty(Of String)()
            End Function
        Dim deniedEntries = PathChecker.EnumerateEntries(deniedRoot, deniedErrors, deniedSkips, lister)
        Check("アクセス拒否: 他のフォルダの走査を継続",
              deniedEntries.Exists(Function(e) e.RelativePath = "open\inner.txt") AndAlso
              deniedEntries.Exists(Function(e) e.RelativePath = "top.txt"))
        Check("アクセス拒否: スキップとして記録",
              deniedSkips.Exists(Function(s) s.Kind = ScanSkipKind.AccessDenied AndAlso
                                             s.RelativePath = "locked"))

        ' --- 260文字超の実パスでも走査を継続(一時フォルダ内) ---
        Dim deepRoot = Path.Combine(work, "deep")
        Dim deepPath = deepRoot
        For i = 1 To 14
            deepPath = Path.Combine(deepPath, New String("d"c, 20))
        Next
        Directory.CreateDirectory(PathChecker.ToLongPath(deepPath))
        File.WriteAllText(PathChecker.ToLongPath(Path.Combine(deepPath, "leaf.txt")), "leaf")
        Dim deepSkips As New List(Of ScanSkip)
        Dim deepEntries = PathChecker.EnumerateEntries(deepRoot, Nothing, deepSkips, Nothing)
        Check("260文字超: 深いファイルまで列挙できる",
              deepEntries.Exists(Function(e) e.RelativePath.EndsWith("leaf.txt")),
              "件数=" & deepEntries.Count.ToString())
        Check("260文字超: サイズも取得できる",
              deepEntries.Find(Function(e) e.RelativePath.EndsWith("leaf.txt")).SizeBytes = 4)
        Directory.Delete(PathChecker.ToLongPath(deepRoot), True)

        ' --- ジャンクションは辿らず、走査を継続する ---
        Dim junctionSource = Path.Combine(work, "junction-source")
        Dim junctionTarget = Path.Combine(work, "junction-target")
        Directory.CreateDirectory(junctionSource)
        Directory.CreateDirectory(junctionTarget)
        File.WriteAllText(Path.Combine(junctionTarget, "target-only.txt"), "t")
        File.WriteAllText(Path.Combine(junctionSource, "normal.txt"), "n")
        Dim junctionPath = Path.Combine(junctionSource, "link")
        Dim junctionMade = False
        Try
            Dim psi As New System.Diagnostics.ProcessStartInfo("cmd.exe",
                "/c mklink /J """ & junctionPath & """ """ & junctionTarget & """") With {
                .UseShellExecute = False, .CreateNoWindow = True,
                .RedirectStandardOutput = True, .RedirectStandardError = True}
            Using proc = System.Diagnostics.Process.Start(psi)
                proc.WaitForExit(10000)
                junctionMade = proc.ExitCode = 0 AndAlso Directory.Exists(junctionPath)
            End Using
        Catch
            junctionMade = False
        End Try
        If junctionMade Then
            Dim junctionSkips As New List(Of ScanSkip)
            Dim junctionEntries = PathChecker.EnumerateEntries(junctionSource, Nothing, junctionSkips, Nothing)
            Check("ジャンクション: 中は辿らない",
                  Not junctionEntries.Exists(Function(e) e.RelativePath.Contains("target-only")))
            Check("ジャンクション: スキップとして記録し他は継続",
                  junctionSkips.Exists(Function(s) s.Kind = ScanSkipKind.ReparsePoint) AndAlso
                  junctionEntries.Exists(Function(e) e.RelativePath = "normal.txt"))
            Directory.Delete(junctionPath, False)
        Else
            Check("ジャンクション: この環境では作成できないため検証を省略", True)
        End If

        ' --- 実フォルダのサイズ合計と容量要約 ---
        Dim capacityScan = PathChecker.ScanFolder(source, destRoot,
            New ScanOptions With {.DestinationAvailableFreeOverride = 1000000L})
        Check("実フォルダ: 必要容量が取得できる",
              capacityScan.Capacity IsNot Nothing AndAlso capacityScan.Capacity.RequiredBytes > 0)
        Check("実フォルダ: 容量要約が概要に入る",
              capacityScan.SummaryText().Contains("空き容量"))

        ' --- 版の出し分け ---
        Check("版: " & EditionGate.DisplayName,
              EditionGate.CanScanSingle AndAlso EditionGate.CanExportCsv AndAlso
              EditionGate.CanCheckDestinationCapacity AndAlso EditionGate.CanResilientScan)
        If EditionGate.IsPro Then
            Check("有料版: 全機能が有効", EditionGate.CanMultiDestination AndAlso
                  EditionGate.CanApplyShortening AndAlso EditionGate.CanImportRobocopyLog AndAlso
                  EditionGate.CanHistoryCompare)
        Else
            Check("無料版: 有料機能は無効", Not EditionGate.CanMultiDestination AndAlso
                  Not EditionGate.CanApplyShortening AndAlso Not EditionGate.CanImportRobocopyLog AndAlso
                  Not EditionGate.CanHistoryCompare)
        End If

        Dim report As New StringBuilder()
        report.AppendLine("移行パス点検 selftest (" & EditionGate.DisplayName & ")")
        report.AppendLine($"合格 {_passed}件 / 不合格 {_failed}件")
        For Each line In _lines
            report.AppendLine(line)
        Next
        File.WriteAllText(Path.Combine(outputDir, "selftest-report.txt"),
                          report.ToString(), New UTF8Encoding(True))
        Console.WriteLine(report.ToString())
        Return If(_failed = 0, 0, 1)
    End Function

    Private Function EnumerableRepeat(value As String, count As Integer) As String()
        Dim items(count - 1) As String
        For i = 0 To count - 1
            items(i) = value
        Next
        Return items
    End Function
End Module
