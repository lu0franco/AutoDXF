Imports Inventor
Imports System

Public Class FlatPatternGenerator
    Private ReadOnly _inventor As Inventor.Application

    Public Sub New(inventor As Inventor.Application)
        _inventor = inventor
    End Sub

    Public Function GetOrCreateFlatPattern(partDoc As PartDocument) As Object
        Logger.Write($"  GetOrCreateFlatPattern para: {partDoc.DisplayName}")

        Dim sheetMetalDef = TryCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
        If sheetMetalDef Is Nothing Then
            Logger.Write("    ERROR: No es SheetMetalComponentDefinition")
            Throw New InvalidOperationException("No es una pieza de chapa")
        End If

        Dim flatPattern As Object = Nothing

        For Each feature As Object In sheetMetalDef.Features
            If feature.GetType().Name = "FlatPatternFeature" Then
                flatPattern = feature
                Logger.Write($"    FlatPatternFeature encontrado en features")
                Exit For
            End If
        Next

        If flatPattern Is Nothing Then
            Logger.Write("    No se encontró FlatPatternFeature en features, intentando sheetMetalDef.FlatPattern...")
            flatPattern = CreateFlatPattern(sheetMetalDef)
            Logger.Write($"    sheetMetalDef.FlatPattern IsNothing: {flatPattern Is Nothing}")
        End If

        Return flatPattern
    End Function

    Public Sub ExportFlatPatternToImage(partDoc As PartDocument, outputPath As String)
        Dim sheetMetalDef = TryCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
        If sheetMetalDef Is Nothing Then Return

        Try
            Dim flatPattern = sheetMetalDef.FlatPattern
            If flatPattern Is Nothing Then
                flatPattern = CreateFlatPattern(sheetMetalDef)
            End If

            If flatPattern IsNot Nothing Then
                Dim oOptions = _inventor.TransientObjects.CreateNameValueMap()
                oOptions.Add("FlatPatternView", True)
                oOptions.Add("IncludeBendAnnotations", True)

                partDoc.SaveCopyAs(outputPath, oOptions)
            End If
        Catch ex As Exception
            Throw New Exception($"Error generando flat pattern: {ex.Message}")
        End Try
    End Sub

    Private Function CreateFlatPattern(sheetMetalDef As SheetMetalComponentDefinition) As Object
        Try
            Return sheetMetalDef.FlatPattern
        Catch
            Return Nothing
        End Try
    End Function

    Public Sub OrientFlatPattern(partDoc As PartDocument, orientation As FlatPatternOrientation)
        Dim sheetMetalDef = TryCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
        Dim flatPattern = sheetMetalDef?.FlatPattern

        If flatPattern Is Nothing Then Return

        Select Case orientation
            Case FlatPatternOrientation.AlignLongestEdge
                AlignToLongestEdge(flatPattern)
            Case FlatPatternOrientation.AlignShortestEdge
                AlignToShortestEdge(flatPattern)
            Case FlatPatternOrientation.FlipHorizontal
            Case FlatPatternOrientation.FlipVertical
        End Select
    End Sub

    Private Sub AlignToLongestEdge(flatPattern As Object)
        ' Implementar análisis geométrico
    End Sub

    Private Sub AlignToShortestEdge(flatPattern As Object)
        ' Implementar análisis geométrico
    End Sub

    Public Function GetFlatPatternDimensions(partDoc As PartDocument) As Tuple(Of Double, Double)
        Try
            Dim sheetMetalDef = TryCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
            If sheetMetalDef Is Nothing Then Return Tuple.Create(0.0, 0.0)

            Dim flatPattern = sheetMetalDef.FlatPattern
            If flatPattern Is Nothing Then Return Tuple.Create(0.0, 0.0)

            Dim rangeBox = flatPattern.RangeBox

            Dim length = Math.Abs(rangeBox.MaxPoint.X - rangeBox.MinPoint.X)
            Dim width = Math.Abs(rangeBox.MaxPoint.Y - rangeBox.MinPoint.Y)

            Return Tuple.Create(length, width)
        Catch
            Return Tuple.Create(0.0, 0.0)
        End Try
    End Function
End Class

Public Enum FlatPatternOrientation
    [Default]
    AlignLongestEdge
    AlignShortestEdge
    FlipHorizontal
    FlipVertical
End Enum