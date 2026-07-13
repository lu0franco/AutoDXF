Imports System.IO
Imports System.Threading

Public Class Logger
    Private Shared ReadOnly _logPath As String = "C:\Temp\DXFExport.log"
    Private Shared _lock As New Object()

    Public Shared Sub Write(message As String)
        Try
            Dim folder = Path.GetDirectoryName(_logPath)
            If Not Directory.Exists(folder) Then
                Directory.CreateDirectory(folder)
            End If

            Dim timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff")
            Dim threadId = Thread.CurrentThread.ManagedThreadId
            Dim line = $"[{timestamp}] [TID:{threadId}] {message}{Environment.NewLine}"

            SyncLock _lock
                File.AppendAllText(_logPath, line)
            End SyncLock
        Catch ex As Exception
            ' Silenciar errores de logging
        End Try
    End Sub

    Public Shared Sub Clear()
        Try
            If File.Exists(_logPath) Then
                File.Delete(_logPath)
            End If
        Catch
        End Try
    End Sub
End Class