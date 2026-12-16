Imports System.Drawing
Imports System.IO
Imports System.Threading.Tasks
Imports System.Windows.Forms

''' <summary>
''' 移行パス点検(無料版)のメイン画面。
''' 移行元フォルダと移行先パスを指定し、移行後のフルパスで点検する。読み取り専用。
''' </summary>
Public Class MainForm
    Inherits Form

    Private ReadOnly _sourceBox As New TextBox()
    Private ReadOnly _destBox As New TextBox()
    Private ReadOnly _maxDepth As New NumericUpDown()
    Private ReadOnly _fileSystemBox As New ComboBox()
    Private ReadOnly _scanButton As New Button()
    Private ReadOnly _exportButton As New Button()
    Private ReadOnly _exportImpactButton As New Button()
    Private ReadOnly _summaryLabel As New Label()
    Private ReadOnly _issueGrid As New DataGridView()
    Private ReadOnly _impactGrid As New DataGridView()
    Private _lastResult As ScanResult

    Public Sub New()
        Text = "移行パス点検 (" & EditionGate.DisplayName & ")"
        Size = New Size(1080, 720)
        MinimumSize = New Size(820, 520)
        StartPosition = FormStartPosition.CenterScreen
        Font = New Font("Yu Gothic UI", 9.5F)

        Dim top As New TableLayoutPanel With {
            .Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(10),
            .ColumnCount = 3, .RowCount = 4}
        top.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 130))
        top.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        top.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 110))

        top.Controls.Add(New Label With {.Text = "移行元フォルダ", .AutoSize = True,
                                         .Anchor = AnchorStyles.Left}, 0, 0)
        _sourceBox.Dock = DockStyle.Fill
        top.Controls.Add(_sourceBox, 1, 0)
        Dim browseSource As New Button With {.Text = "参照...", .Dock = DockStyle.Fill}
        AddHandler browseSource.Click, Sub() BrowseInto(_sourceBox, "移行元フォルダを選んでください")
        top.Controls.Add(browseSource, 2, 0)

        top.Controls.Add(New Label With {.Text = "移行先パス", .AutoSize = True,
                                         .Anchor = AnchorStyles.Left}, 0, 1)
        _destBox.Dock = DockStyle.Fill
        top.Controls.Add(_destBox, 1, 1)
        Dim browseDest As New Button With {.Text = "参照...", .Dock = DockStyle.Fill}
        AddHandler browseDest.Click, Sub() BrowseInto(_destBox, "移行先フォルダを選んでください(未作成のパスは直接入力できます)")
        top.Controls.Add(browseDest, 2, 1)

        Dim hint As New Label With {
            .Text = "移行先はまだ存在しなくてもかまいません(例: \\server\share\archive\2026 のような予定パスを入力)。" &
                    "点検は読み取り専用で、ファイルは変更しません。基準: Windows 260文字 / Excel 218文字 / Synology 名前255バイト(UTF-8)。" &
                    "移行先の空き容量とFAT32の4GB制限も点検します。走査は260文字超・アクセス拒否・ジャンクションでも継続します。",
            .AutoSize = True, .MaximumSize = New Size(900, 0)}
        top.Controls.Add(hint, 1, 2)

        Dim optionsPanel As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .AutoSize = True}
        optionsPanel.Controls.Add(New Label With {.Text = "階層の目安(段)", .AutoSize = True,
                                                  .Padding = New Padding(0, 5, 4, 0)})
        _maxDepth.Minimum = 1
        _maxDepth.Maximum = 100
        _maxDepth.Value = 10
        _maxDepth.Width = 60
        optionsPanel.Controls.Add(_maxDepth)
        optionsPanel.Controls.Add(New Label With {.Text = "移行先の形式", .AutoSize = True,
                                                  .Padding = New Padding(8, 5, 4, 0)})
        _fileSystemBox.DropDownStyle = ComboBoxStyle.DropDownList
        _fileSystemBox.Items.AddRange({"自動判定", "FAT32として点検", "FAT32制限なし"})
        _fileSystemBox.SelectedIndex = 0
        _fileSystemBox.Width = 150
        optionsPanel.Controls.Add(_fileSystemBox)
        _scanButton.Text = "点検する"
        _scanButton.Width = 120
        AddHandler _scanButton.Click, AddressOf OnScan
        optionsPanel.Controls.Add(_scanButton)
        _exportButton.Text = "問題一覧をCSV書き出し"
        _exportButton.Width = 190
        _exportButton.Enabled = False
        AddHandler _exportButton.Click, AddressOf OnExportIssues
        optionsPanel.Controls.Add(_exportButton)
        _exportImpactButton.Text = "短縮試算をCSV書き出し"
        _exportImpactButton.Width = 190
        _exportImpactButton.Enabled = False
        AddHandler _exportImpactButton.Click, AddressOf OnExportImpacts
        optionsPanel.Controls.Add(_exportImpactButton)
        top.Controls.Add(optionsPanel, 1, 3)

        _summaryLabel.Dock = DockStyle.Top
        _summaryLabel.AutoSize = True
        _summaryLabel.Padding = New Padding(10, 4, 10, 4)
        _summaryLabel.Text = "移行元と移行先を指定して「点検する」を押してください。"

        Dim split As New SplitContainer With {
            .Dock = DockStyle.Fill, .Orientation = Orientation.Horizontal,
            .SplitterDistance = 380}
        SetupGrid(_issueGrid, {"種類", "深刻度", "相対パス", "移行後のパス", "実測", "基準", "超過", "詳細"})
        SetupGrid(_impactGrid, {"短縮候補フォルダ", "現在の名前", "短縮後の名前の例", "短縮文字数",
                                "配下の超過", "直る件数", "残る件数", "Excel基準でも直る"})
        Dim issuePanel As New Panel With {.Dock = DockStyle.Fill}
        issuePanel.Controls.Add(_issueGrid)
        issuePanel.Controls.Add(New Label With {.Text = "問題一覧", .Dock = DockStyle.Top, .AutoSize = True})
        Dim impactPanel As New Panel With {.Dock = DockStyle.Fill}
        impactPanel.Controls.Add(_impactGrid)
        impactPanel.Controls.Add(New Label With {
            .Text = "どのフォルダ名を短くすれば何件直るか(260文字超過の試算、直る件数の多い順)",
            .Dock = DockStyle.Top, .AutoSize = True})
        split.Panel1.Controls.Add(issuePanel)
        split.Panel2.Controls.Add(impactPanel)

        Dim proNote As New Label With {
            .Dock = DockStyle.Bottom, .AutoSize = True, .Padding = New Padding(10, 4, 10, 8),
            .Text = "有料版では、複数移行先の同時試算、移行先プリセット判定、衝突グループと修正案、" &
                    "短縮候補の一括適用(プレビュー・元に戻す付き)、差分再スキャン、robocopyログ取り込み、定期再点検(履歴比較)が使えます。"}

        Controls.Add(split)
        Controls.Add(_summaryLabel)
        Controls.Add(top)
        Controls.Add(proNote)
    End Sub

    Private Sub SetupGrid(grid As DataGridView, headers As String())
        grid.Dock = DockStyle.Fill
        grid.ReadOnly = True
        grid.AllowUserToAddRows = False
        grid.AllowUserToDeleteRows = False
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
        For Each header In headers
            grid.Columns.Add(header, header)
        Next
        grid.Columns(0).Width = 170
        If grid.Columns.Count > 2 Then grid.Columns(2).Width = 320
        If grid.Columns.Count > 3 Then grid.Columns(3).Width = 320
    End Sub

    Private Sub BrowseInto(box As TextBox, description As String)
        Using dialog As New FolderBrowserDialog With {.Description = description}
            If dialog.ShowDialog(Me) = DialogResult.OK Then
                box.Text = dialog.SelectedPath
            End If
        End Using
    End Sub

    Private Async Sub OnScan(sender As Object, e As EventArgs)
        Dim source = _sourceBox.Text.Trim()
        Dim dest = _destBox.Text.Trim()
        If source = "" OrElse Not Directory.Exists(source) Then
            MessageBox.Show(Me, "移行元フォルダを指定してください(実在するフォルダ)。",
                            "移行パス点検", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If dest = "" Then
            MessageBox.Show(Me, "移行先パスを入力してください(未作成の予定パスでもかまいません)。",
                            "移行パス点検", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        _scanButton.Enabled = False
        _summaryLabel.Text = "点検中..."
        Try
            Dim options As New ScanOptions With {
                .MaxDepth = CInt(_maxDepth.Value),
                .DestinationFileSystemOverride = SelectedFileSystemOverride()}
            Dim result = Await Task.Run(Function() PathChecker.ScanFolder(source, dest, options))
            _lastResult = result
            ShowResult(result)
        Catch ex As Exception
            MessageBox.Show(Me, "点検に失敗しました。" & vbLf & ex.Message,
                            "移行パス点検", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            _scanButton.Enabled = True
        End Try
    End Sub

    Private Function SelectedFileSystemOverride() As String
        Select Case _fileSystemBox.SelectedIndex
            Case 1 : Return "FAT32"
            Case 2 : Return "NONE"
            Case Else : Return ""
        End Select
    End Function

    Private Sub ShowResult(result As ScanResult)
        _summaryLabel.Text = result.SummaryText() &
            $" / Windows超過 {result.CountOf(IssueKind.WindowsPathTooLong)}件、" &
            $"Excel超過 {result.CountOf(IssueKind.ExcelPathTooLong)}件、" &
            $"Synology超過 {result.CountOf(IssueKind.SynologyNameTooLong)}件、" &
            $"予約名 {result.CountOf(IssueKind.ReservedName)}件、" &
            $"衝突 {result.CountOf(IssueKind.NameCollision)}件、" &
            $"FAT32超過 {result.CountOf(IssueKind.Fat32FileTooLarge)}件、" &
            $"スキップ {result.SkippedEntries.Count}件"
        _issueGrid.Rows.Clear()
        For Each issue In result.Issues
            _issueGrid.Rows.Add(issue.KindLabel, issue.SeverityLabel, issue.RelativePath,
                                issue.DestinationPath, issue.Measured, issue.Limit,
                                issue.Excess, issue.Detail)
        Next
        _impactGrid.Rows.Clear()
        For Each impact In result.FolderImpacts
            _impactGrid.Rows.Add(impact.RelativeFolder, impact.FolderName, impact.SuggestedName,
                                 impact.ShortenBy, impact.AffectedCount, impact.FixedCount,
                                 impact.RemainingCount, impact.ExcelFixedCount)
        Next
        _exportButton.Enabled = True
        _exportImpactButton.Enabled = True
    End Sub

    Private Sub OnExportIssues(sender As Object, e As EventArgs)
        If _lastResult Is Nothing Then Return
        Using dialog As New SaveFileDialog With {
            .Filter = "CSVファイル (*.csv)|*.csv", .FileName = "path-check-issues.csv"}
            If dialog.ShowDialog(Me) = DialogResult.OK Then
                CsvExport.WriteIssuesCsv(dialog.FileName, _lastResult)
                MessageBox.Show(Me, "書き出しました: " & dialog.FileName, "移行パス点検",
                                MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If
        End Using
    End Sub

    Private Sub OnExportImpacts(sender As Object, e As EventArgs)
        If _lastResult Is Nothing Then Return
        Using dialog As New SaveFileDialog With {
            .Filter = "CSVファイル (*.csv)|*.csv", .FileName = "path-check-shortening.csv"}
            If dialog.ShowDialog(Me) = DialogResult.OK Then
                CsvExport.WriteFolderImpactsCsv(dialog.FileName, _lastResult)
                MessageBox.Show(Me, "書き出しました: " & dialog.FileName, "移行パス点検",
                                MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If
        End Using
    End Sub
End Class
