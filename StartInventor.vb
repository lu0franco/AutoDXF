Imports System.Diagnostics

Module StartInventor
    Sub Main()
        ' Ruta de Inventor
        Dim inventorPath As String = "C:\Program Files\Autodesk\Inventor 2027\Bin\Inventor.exe"
        
        ' Iniciar Inventor
        Dim process As New Process()
        process.StartInfo.FileName = inventorPath
        process.StartInfo.WorkingDirectory = "C:\Program Files\Autodesk\Inventor 2027\Bin"
        process.Start()
        
        ' Esperar a que el proceso inicie
        process.WaitForInputIdle()
        
        ' Mantener este proceso vivo para que el debugger pueda attached
        ' El usuario debe adjuntar manualmente a Inventor.exe
        Console.WriteLine("Inventor iniciado. PID: " & process.Id)
        Console.WriteLine("Presiona Enter para cerrar este wrapper...")
        Console.ReadLine()
    End Sub
End Module
