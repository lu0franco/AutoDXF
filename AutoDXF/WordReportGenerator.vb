Imports Word = Microsoft.Office.Interop.Word
Imports System
Imports System.IO
Imports System.Collections.Generic

Public Class WordReportGenerator
    Public Sub GenerateReport(outputPath As String, parts As List(Of SheetMetalPart))
        Dim wordApp As Word.Application = Nothing
        Dim doc As Word.Document = Nothing

        Try
            wordApp = New Word.Application()
            wordApp.Visible = False
            doc = wordApp.Documents.Add()

            Dim title = doc.Paragraphs.Add()
            title.Range.Text = "Sheet Metal Parts Report" & Environment.NewLine
            title.Range.Font.Size = 18
            title.Range.Font.Bold = 1
            title.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter

            Dim rows = parts.Count + 1
            Dim cols = 9

            Dim table = doc.Tables.Add(doc.Range(), rows, cols)
            table.Borders.Enable = 1

            ' NUEVO: Agregada columna Model State
            Dim headers() As String = {"Preview", "Description", "Material",
                                      "Thickness", "Flat Length", "Flat Width",
                                      "Part Number", "Model State", "Quantity"}

            For i = 0 To headers.Length - 1
                table.Cell(1, i + 1).Range.Text = headers(i)
                table.Cell(1, i + 1).Range.Bold = 1
            Next

            For i = 0 To parts.Count - 1
                Dim part = parts(i)
                Dim row = i + 2

                If File.Exists(part.PreviewImagePath) Then
                    Dim cell = table.Cell(row, 1)
                    cell.Range.InlineShapes.AddPicture(part.PreviewImagePath)
                    cell.Height = 60
                End If

                table.Cell(row, 2).Range.Text = part.Description
                table.Cell(row, 3).Range.Text = part.Material
                table.Cell(row, 4).Range.Text = part.Thickness.ToString("F2")
                table.Cell(row, 5).Range.Text = part.FlatPatternLength.ToString("F2")
                table.Cell(row, 6).Range.Text = part.FlatPatternWidth.ToString("F2")
                table.Cell(row, 7).Range.Text = part.PartNumber
                ' NUEVO: Columna Model State
                table.Cell(row, 8).Range.Text = part.ModelStateName
                table.Cell(row, 9).Range.Text = part.Quantity.ToString()
            Next

            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow)

            doc.SaveAs2(outputPath)

        Finally
            If doc IsNot Nothing Then doc.Close()
            If wordApp IsNot Nothing Then wordApp.Quit()
            GC.Collect()
        End Try
    End Sub
End Class
