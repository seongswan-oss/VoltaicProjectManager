Imports System.IO

''' <summary>오류를 Logs\error_yyyyMMdd.log 에 남긴다. 기록 실패는 무시한다.</summary>
Public Module AppLog

    Public Sub Write(context As String, ex As Exception)
        Try
            Directory.CreateDirectory(LogsDir)
            Dim logFile = Path.Combine(LogsDir, $"error_{Date.Now:yyyyMMdd}.log")
            Dim text = $"[{Date.Now:yyyy-MM-dd HH:mm:ss}] {context}{Environment.NewLine}{ex}{Environment.NewLine}{Environment.NewLine}"
            File.AppendAllText(logFile, text)
        Catch
            ' 로그를 못 남겨도 프로그램은 계속 진행한다.
        End Try
    End Sub

End Module
