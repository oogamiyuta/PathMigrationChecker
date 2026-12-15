Imports System.IO
Imports System.Text

''' <summary>点検結果のCSV書き出し(UTF-8 BOM付きでExcelでそのまま開ける)。</summary>
Public Module CsvExport

    Private Function Escape(value As String) As String
        If value Is Nothing Then Return ""
        If value.Contains(",") OrElse value.Contains("""") OrElse
           value.Contains(vbCr) OrElse value.Contains(vbLf) Then
            Return """" & value.Replace("""", """""") & """"
        End If
        Return value
    End Function

    Public Function IssuesToCsv(result As ScanResult) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("種類,深刻度,種別,相対パス,移行後のパス,実測値,基準,超過,詳細")
        For Each issue In result.Issues
            sb.AppendLine(String.Join(",", {
                Escape(issue.KindLabel), Escape(issue.SeverityLabel),
                Escape(If(issue.IsDirectory, "フォルダ", "ファイル")),
                Escape(issue.RelativePath), Escape(issue.DestinationPath),
                issue.Measured.ToString(), issue.Limit.ToString(),
                issue.Excess.ToString(), Escape(issue.Detail)}))
        Next
        Return sb.ToString()
    End Function

    Public Function FolderImpactsToCsv(result As ScanResult) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("フォルダ(相対パス),現在の名前,短縮後の名前の例,短縮文字数,配下の260文字超過件数,直る件数,残る件数,Excel基準でも直る件数")
        For Each impact In result.FolderImpacts
            sb.AppendLine(String.Join(",", {
                Escape(impact.RelativeFolder), Escape(impact.FolderName),
                Escape(impact.SuggestedName), impact.ShortenBy.ToString(),
                impact.AffectedCount.ToString(), impact.FixedCount.ToString(),
                impact.RemainingCount.ToString(), impact.ExcelFixedCount.ToString()}))
        Next
        Return sb.ToString()
    End Function

    Public Sub WriteIssuesCsv(path As String, result As ScanResult)
        File.WriteAllText(path, IssuesToCsv(result), New UTF8Encoding(True))
    End Sub

    Public Sub WriteFolderImpactsCsv(path As String, result As ScanResult)
        File.WriteAllText(path, FolderImpactsToCsv(result), New UTF8Encoding(True))
    End Sub
End Module
