Imports Inventor
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq

Public Class SheetMetalDetector
    Private ReadOnly _inventor As Inventor.Application

    Public Sub New(inventor As Inventor.Application)
        _inventor = inventor
    End Sub

    Public Function FindSheetMetalParts(asmDoc As AssemblyDocument) As List(Of SheetMetalPart)
        Logger.Write("=== INICIO BUSQUEDA DE PIEZAS DE CHAPA ===")
        Dim flatParts As New List(Of SheetMetalPart)()

        Dim topOccurrences = asmDoc.ComponentDefinition.Occurrences
        For Each occ As ComponentOccurrence In topOccurrences
            Try
                FindSheetMetalPartsRecursive(occ, flatParts)
            Catch ex As Exception
                Logger.Write($"  [Detector] Error en ocurrencia raíz {occ.Name}: {ex.Message}")
            End Try
        Next

        ' =================================================================
        ' Deduplicar por UniqueId (FullPath|ModelStateName)
        ' Esto hace que cada Estado de Modelo sea una fila independiente
        ' =================================================================
        Logger.Write($"  Piezas encontradas antes de deduplicar: {flatParts.Count}")
        Dim uniqueParts = DeduplicateByUniqueId(flatParts)
        Logger.Write($"  Piezas después de deduplicar: {uniqueParts.Count}")

        ' === LÓGICA DE AGRUPACIÓN JERÁRQUICA (espejos) ===
        Dim masterParts As New List(Of SheetMetalPart)()

        For Each p In uniqueParts
            If p.Espejado AndAlso Not String.IsNullOrEmpty(p.PartNumberOriginal) Then
                ' Buscar si ya existe su "Maestra" en la lista final
                Dim master = masterParts.FirstOrDefault(Function(m) m.PartNumber = p.PartNumberOriginal AndAlso m.ModelStateName = p.ModelStateName)

                If master IsNot Nothing Then
                    p.IsMaster = False
                    master.ChildParts.Add(p)
                    master.CantidadIzquierda += p.Quantity
                    Logger.Write($"  [Agrupación] Añadida pieza espejada {p.FileName} ({p.ModelStateName}) como hija de {master.FileName}")
                Else
                    masterParts.Add(p)
                End If
            Else
                masterParts.Add(p)
            End If
        Next

        ' Actualizar las cantidades derechas de las maestras que sí tienen hijas espejadas
        For Each master In masterParts
            If master.ChildParts.Count > 0 Then
                master.CantidadDerecha = master.Quantity
            End If
        Next

        Logger.Write($"=== FIN BUSQUEDA DE PIEZAS DE CHAPA (Resultado: {masterParts.Count} maestras) ===")
        Return masterParts
    End Function

    Private Sub FindSheetMetalPartsRecursive(occ As ComponentOccurrence, flatParts As List(Of SheetMetalPart))
        ' 1. EVITAR CRASH CON COMPONENTES SUPRIMIDOS
        ' Si está suprimido en el ensamblaje, no lo procesamos (es lo correcto para el diseño activo)
        Dim isSuppressed As Boolean = False
        Try
            isSuppressed = occ.Suppressed
        Catch exSupp As Exception
            isSuppressed = True
        End Try

        If isSuppressed Then Exit Sub

        ' 2. EVITAR CRASH CON COMPONENTES VIRTUALES
        Try
            If TypeOf occ.Definition Is VirtualComponentDefinition Then Exit Sub
        Catch exDef As Exception
            Exit Sub
        End Try

        ' 3. RECURSIVIDAD SI ES UN SUBENSAMBLAJE
        Dim isAssembly As Boolean = False
            Dim subOccs As ComponentOccurrences = Nothing
            Try
                If occ.Definition.Document.DocumentType = DocumentTypeEnum.kAssemblyDocumentObject Then
                    isAssembly = True
                    subOccs = occ.SubOccurrences
                End If
            Catch exAsm As Exception
                isAssembly = False
            End Try

            ' Si es un subensamblaje activo, recorremos sus hijos y salimos
            If isAssembly AndAlso subOccs IsNot Nothing Then
                For Each subOcc As ComponentOccurrence In subOccs
                    Try
                        FindSheetMetalPartsRecursive(subOcc, flatParts)
                    Catch exRecurse As Exception
                        Logger.Write($"  [Detector] Error en subocurrencia {subOcc.Name}: {exRecurse.Message}")
                    End Try
                Next
                Exit Sub
            End If

            ' 4. DETECTAR PIEZA DE CHAPA (SHEET METAL) EN EL DOCUMENTO DE MIEMBRO ACTIVO
            Dim partDoc As PartDocument = Nothing
            Try
                ' occ.Definition.Document devuelve directamente el miembro del Estado de Modelo Activo
                Dim refDoc As Document = TryCast(occ.Definition.Document, Document)
                If refDoc IsNot Nothing AndAlso refDoc.DocumentType = DocumentTypeEnum.kPartDocumentObject Then
                    partDoc = DirectCast(refDoc, PartDocument)
                End If
            Catch exDoc As Exception
                ' Silencioso para evitar romper la recursividad
            End Try

            If partDoc IsNot Nothing Then
                Dim isSheetMetal As Boolean = False
                Try
                    isSheetMetal = (partDoc.SubType = "{9C464203-9BAE-11D3-8BAD-0060B0CE6DCB}")
                Catch exSubtype As Exception
                    isSheetMetal = False
                End Try

                If isSheetMetal Then
                    Try
                        ' Obtener el nombre del Estado de Modelo Activo en la ocurrencia
                        Dim activeModelStateName As String = "primary"
                        Try
                            activeModelStateName = occ.ActiveModelState
                            If String.IsNullOrEmpty(activeModelStateName) Then
                                activeModelStateName = "primary"
                            End If
                        Catch exState As Exception
                            activeModelStateName = "primary"
                        End Try

                        Dim newPart As New SheetMetalPart()
                        newPart.Occurrence = occ
                        newPart.FileName = System.IO.Path.GetFileName(partDoc.FullFileName)
                        newPart.FullPath = partDoc.FullFileName
                        newPart.ModelStateName = activeModelStateName
                        newPart.IsModelState = (activeModelStateName.ToLower() <> "primary")
                        newPart.Quantity = 1

                        ' CRÍTICO: Usamos directamente partDoc (el documento del miembro activo del Model State)
                        ' para que mantenga sus iProperties y dimensiones personalizadas de ese estado de modelo.
                        newPart.PartDocument = partDoc

                        ' Extraer propiedades e iProperties correspondientes a este Estado de Modelo
                        ExtractProperties(newPart)

                        flatParts.Add(newPart)
                        Logger.Write($"  [Detector] Encontrada chapa: {newPart.FileName} | Estado: {newPart.ModelStateName} | PN: {newPart.PartNumber}")

                    Catch exProc As Exception
                        Logger.Write($"  [Detector] Error procesando chapa {partDoc.DisplayName}: {exProc.Message}")
                    End Try
                End If
            End If
    End Sub

    Private Sub ExtractProperties(part As SheetMetalPart)
        Dim doc = part.PartDocument
        If doc Is Nothing Then Exit Sub

        Try
            Dim summaryInfo = doc.PropertySets.Item("Inventor Summary Information")
            Dim designTracking = doc.PropertySets.Item("Design Tracking Properties")

            Try
                part.PartNumber = designTracking.Item("Part Number").Value.ToString()
            Catch
                part.PartNumber = System.IO.Path.GetFileNameWithoutExtension(part.FileName)
            End Try

            Try
                part.Description = designTracking.Item("Description").Value.ToString()
            Catch
                part.Description = ""
            End Try

            Try
                part.StockNumber = designTracking.Item("Stock Number").Value.ToString()
            Catch
                part.StockNumber = ""
            End Try

            Try
                Dim userProps = doc.PropertySets.Item("Inventor User Defined Properties")
                part.MaterialPlano = userProps.Item("MATERIAL_PLANO").Value.ToString()
            Catch
                part.MaterialPlano = ""
            End Try

            Try
                part.Material = doc.ActiveMaterial.Name
            Catch
                part.Material = "Generic"
            End Try

            Dim smDef = TryCast(doc.ComponentDefinition, SheetMetalComponentDefinition)
            If smDef IsNot Nothing Then
                Try
                    Dim val = smDef.Thickness.Value
                    part.Thickness = val * 10.0
                Catch
                    part.Thickness = 0.0
                End Try
            End If

            part.Espejado = False
            part.EspejadoDetectadoPor = ""

            If part.Occurrence IsNot Nothing AndAlso IsMirrorPattern(part.Occurrence) Then
                part.Espejado = True
                part.EspejadoDetectadoPor = "MirrorPattern"
            End If

            If Not part.Espejado Then
                Dim nameUpper = part.FileName.ToUpper()
                If nameUpper.Contains("_MIR.") OrElse nameUpper.Contains("-MIR.") OrElse nameUpper.Contains(" MIR.") Then
                    part.Espejado = True
                    part.EspejadoDetectadoPor = "FileName"
                End If
            End If

            If Not part.Espejado AndAlso Not String.IsNullOrEmpty(part.PartNumber) Then
                Dim pnUpper = part.PartNumber.ToUpper()
                If pnUpper.EndsWith("_MIR") OrElse pnUpper.EndsWith("-MIR") OrElse pnUpper.EndsWith(" MIR") OrElse pnUpper.EndsWith("MIR") Then
                    part.Espejado = True
                    part.EspejadoDetectadoPor = "PartNumber"
                End If
            End If

            If part.Espejado Then
                part.PartNumberOriginal = GetNormalPNFromMirror(doc, part.PartNumber)
                part.CantidadIzquierda = 1
                part.CantidadDerecha = 0
            Else
                part.CantidadIzquierda = 0
                part.CantidadDerecha = 1
            End If

        Catch ex As Exception
            Logger.Write($"  [Detector] Error extrayendo propiedades de {doc.DisplayName}: {ex.Message}")
        End Try
    End Sub

    Private Function IsMirrorPattern(occ As ComponentOccurrence) As Boolean
        Try
            Dim parentPattern As OccurrencePattern = occ.PatternOccurrence?.ParentPattern
            If parentPattern IsNot Nothing Then
                Dim typeName As String = Microsoft.VisualBasic.Information.TypeName(parentPattern)
                If typeName.Contains("Mirror") OrElse parentPattern.Type.ToString().Contains("Mirror") Then
                    Return True
                End If
            End If
        Catch
        End Try
        Return False
    End Function

    Private Function GetNormalPNFromMirror(partDoc As PartDocument, pnActual As String) As String
        Try
            Dim refComponents = partDoc.ComponentDefinition.ReferenceComponents
            If refComponents.DerivedPartComponents.Count > 0 Then
                Dim derived = refComponents.DerivedPartComponents.Item(1)
                Dim referedDoc = derived.ReferencedDocumentDescriptor.ReferencedDocument
                Dim pnRef = GetSafePN(referedDoc)
                If pnRef <> "" Then
                    Return pnRef
                End If
            End If
        Catch
        End Try

        If pnActual <> "" Then
            Return StripMIR(pnActual)
        End If

        Return ""
    End Function

    Private Function GetSafePN(d As Document) As String
        Try
            Return d.PropertySets.Item("Design Tracking Properties").Item("Part Number").Value.ToString()
        Catch
            Return ""
        End Try
    End Function

    Private Function StripMIR(s As String) As String
        Dim t As String = s
        t = t.Replace("_MIR", "")
        t = t.Replace("-MIR", "")
        t = t.Replace(" MIR", "")
        t = t.Replace("MIR", "")
        Return Trim(t)
    End Function

    Private Function DeduplicateByUniqueId(parts As List(Of SheetMetalPart)) As List(Of SheetMetalPart)
        Dim uniqueDict As New Dictionary(Of String, SheetMetalPart)()

        For Each p In parts
            Dim key As String = p.UniqueId

            If Not uniqueDict.ContainsKey(key) Then
                uniqueDict.Add(key, p)
            Else
                uniqueDict(key).Quantity += 1
            End If
        Next

        Return uniqueDict.Values.ToList()
    End Function
End Class