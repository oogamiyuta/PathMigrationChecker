Imports System.IO

Public Module Diagnostics
    Public Function SaveCrashLog(ex As Exception) As String
        Try
            Dim dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "PathMigrationChecker", "logs")
            Directory.CreateDirectory(dir)
            Dim logPath = Path.Combine(dir,
                "crash-" & DateTime.Now.ToString("yyyyMMdd-HHmmss") & ".log")
            File.WriteAllText(logPath,
                DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & vbCrLf &
                EditionGate.DisplayName & vbCrLf & ex.ToString())
            Return logPath
        Catch
            Return ""
        End Try
    End Function
End Module
