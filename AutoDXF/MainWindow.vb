Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports Inv = Inventor

Public Class MainWindow
    Inherits Form

    Private dgParts As DataGridView
    Private btnFindParts As Button
    Private btnGenerateFlat As Button
    Private btnAutoFlip As Button
    Private btnExport As Button
    Private btnExportWord As Button
    Private btnSettings As Button
    Private progBar As ProgressBar
    Private lblStatus As Label

    Private ReadOnly _inventor As Inv.Application
    Private ReadOnly _service As InventorService

    Private _masterPartsList As New List(Of SheetMetalPart)()
    Private _displayList As New BindingList(Of SheetMetalPart)()

    Private _sortAscending As Boolean = True
    Private _lastSortedColumn As String = ""
    Private _tempFolder As String
    Private _calculatedProjectCortesFolder As String = ""

    Public Sub New(inventor As Inv.Application)
        _inventor = inventor
        _service = New InventorService(inventor)

        _tempFolder = Path.Combine(Path.GetTempPath(), "AutoDXF", Guid.NewGuid().ToString())
        Directory.CreateDirectory(_tempFolder)

        BuildUI()
        WireEvents()
    End Sub

    Private Sub BuildUI()
        Text = "AutoDXF Export Pro"
        Width = 1450
        Height = 700
        StartPosition = FormStartPosition.CenterScreen

        Dim table As New TableLayoutPanel With {.Dock = DockStyle.Fill, .RowCount = 4, .ColumnCount = 1}
        table.RowStyles.Add(New RowStyle(SizeType.Absolute, 50.0!))
        table.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0!))
        table.RowStyles.Add(New RowStyle(SizeType.Absolute, 40.0!))
        table.RowStyles.Add(New RowStyle(SizeType.Absolute, 30.0!))

        Dim pnlButtons As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .Padding = New Padding(5)}
        btnFindParts = New Button With {.Text = "Buscar Piezas", .Width = 120, .Height = 30}
        btnGenerateFlat = New Button With {.Text = "Generar Desarrollos", .Width = 130, .Height = 30, .Enabled = False}
        btnAutoFlip = New Button With {.Text = "Alinear Bordes", .Width = 120, .Height = 30, .Enabled = False}
        btnSettings = New Button With {.Text = "Configuración", .Width = 100, .Height = 30}
        pnlButtons.Controls.AddRange({btnFindParts, btnGenerateFlat, btnAutoFlip, btnSettings})

        dgParts = New DataGridView With {
            .Dock = DockStyle.Fill,
            .AutoGenerateColumns = False,
            .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .RowTemplate = New DataGridViewRow With {.Height = 28}
        }

        Dim colSel As New DataGridViewCheckBoxColumn With {.DataPropertyName = "IsSelected", .HeaderText = "Sel", .Width = 40}
        Dim colStock As New DataGridViewTextBoxColumn With {.DataPropertyName = "StockNumber", .HeaderText = "Nombre Almacenamiento (Stock) ↕", .Width = 220, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colModelState As New DataGridViewTextBoxColumn With {.DataPropertyName = "ModelStateName", .HeaderText = "Estado Modelo ↕", .Width = 130, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colPartNum As New DataGridViewTextBoxColumn With {.DataPropertyName = "PartNumber", .HeaderText = "PartNumber ↕", .Width = 140, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colDesc As New DataGridViewTextBoxColumn With {.DataPropertyName = "Description", .HeaderText = "Descripción ↕", .Width = 180, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colMat As New DataGridViewTextBoxColumn With {.DataPropertyName = "Material", .HeaderText = "Material ↕", .Width = 110, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colThk As New DataGridViewTextBoxColumn With {.DataPropertyName = "Thickness", .HeaderText = "Espesor ↕", .Width = 70, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        colThk.DefaultCellStyle.Format = "N1"
        Dim colQty As New DataGridViewTextBoxColumn With {.DataPropertyName = "Quantity", .HeaderText = "Cant. ↕", .Width = 60, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colQtyDer As New DataGridViewTextBoxColumn With {.DataPropertyName = "CantidadDerecha", .HeaderText = "Cant. Derecha ↕", .Width = 100, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colQtyIzq As New DataGridViewTextBoxColumn With {.DataPropertyName = "CantidadIzquierda", .HeaderText = "Cant. Izquierda ↕", .Width = 100, .ReadOnly = True, .SortMode = DataGridViewColumnSortMode.Programmatic}
        Dim colMir As New DataGridViewCheckBoxColumn With {.DataPropertyName = "Espejado", .HeaderText = "Espejado", .Width = 75, .ReadOnly = False}
        Dim colWarn As New DataGridViewTextBoxColumn With {.DataPropertyName = "ThicknessMismatchMessage", .HeaderText = "Advertencias", .Width = 220, .ReadOnly = True}
        colWarn.DefaultCellStyle.ForeColor = Color.Red

        dgParts.Columns.AddRange({colSel, colStock, colModelState, colPartNum, colDesc, colMat, colThk, colQty, colQtyDer, colQtyIzq, colMir, colWarn})

        Dim pnlExport As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .Padding = New Padding(5), .FlowDirection = FlowDirection.RightToLeft}
        btnExport = New Button With {.Text = "Exportar DXF", .Width = 120, .Height = 30, .Enabled = False}
        btnExportWord = New Button With {.Text = "Reporte Word", .Width = 120, .Height = 30, .Enabled = False}
        pnlExport.Controls.AddRange({btnExport, btnExportWord})

        progBar = New ProgressBar With {.Dock = DockStyle.Fill, .Style = ProgressBarStyle.Marquee, .Visible = False}
        lblStatus = New Label With {.Text = "Listo", .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft}

        Dim tableStatus As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2}
        tableStatus.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30.0!))
        tableStatus.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 70.0!))
        tableStatus.Controls.Add(progBar, 0, 0)
        tableStatus.Controls.Add(lblStatus, 1, 0)

        table.Controls.Add(pnlButtons, 0, 0)
        table.Controls.Add(dgParts, 0, 1)
        table.Controls.Add(pnlExport, 0, 2)
        table.Controls.Add(tableStatus, 0, 3)
        Controls.Add(table)

        dgParts.DataSource = _displayList
    End Sub

    Private Sub WireEvents()
        AddHandler btnFindParts.Click, AddressOf BtnFindParts_Click
        AddHandler btnGenerateFlat.Click, AddressOf BtnGenerateFlat_Click
        AddHandler btnAutoFlip.Click, AddressOf BtnAutoFlip_Click
        AddHandler btnExport.Click, AddressOf BtnExport_Click
        AddHandler btnExportWord.Click, AddressOf BtnExportWord_Click
        AddHandler btnSettings.Click, AddressOf BtnSettings_Click
        AddHandler dgParts.CellFormatting, AddressOf DgParts_CellFormatting
        AddHandler dgParts.CellClick, AddressOf DgParts_CellClick
        AddHandler dgParts.ColumnHeaderMouseClick, AddressOf DgParts_ColumnHeaderMouseClick
        AddHandler dgParts.CurrentCellDirtyStateChanged, AddressOf DgParts_CurrentCellDirtyStateChanged
        AddHandler Me.FormClosing, AddressOf Window_Closing
    End Sub

    Private Sub DgParts_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
        If e.RowIndex < 0 OrElse e.RowIndex >= dgParts.Rows.Count Then Return

        Dim part As SheetMetalPart = TryCast(dgParts.Rows(e.RowIndex).DataBoundItem, SheetMetalPart)
        If part Is Nothing Then Return

        If part.ThicknessMismatch Then
            e.CellStyle.BackColor = Color.LightYellow
            e.CellStyle.ForeColor = Color.DarkRed
        End If

        ' NUEVO: Resaltar estados de modelo que no son primary
        If part.IsModelState Then
            dgParts.Rows(e.RowIndex).DefaultCellStyle.BackColor = Color.FromArgb(230, 245, 255)
            dgParts.Rows(e.RowIndex).DefaultCellStyle.Font = New Font(dgParts.Font, FontStyle.Italic)
        End If

        If e.ColumnIndex = 1 Then
            If part.IsMaster Then
                If part.ChildParts.Count > 0 Then
                    Dim prefix = If(part.IsExpanded, "[-]  ", "[+]  ")
                    e.Value = prefix & part.StockNumber
                End If
            Else
                e.Value = "      └─ " & part.StockNumber
            End If
            e.FormattingApplied = True
        End If

        If Not part.IsMaster Then
            dgParts.Rows(e.RowIndex).DefaultCellStyle.BackColor = Color.FromArgb(245, 245, 250)
            dgParts.Rows(e.RowIndex).DefaultCellStyle.ForeColor = Color.DimGray
        End If
    End Sub

    Private Sub DgParts_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Or e.ColumnIndex <> 1 Then Return

        Dim part As SheetMetalPart = TryCast(dgParts.Rows(e.RowIndex).DataBoundItem, SheetMetalPart)
        If part IsNot Nothing AndAlso part.IsMaster AndAlso part.ChildParts.Count > 0 Then
            part.IsExpanded = Not part.IsExpanded
            RefreshDisplayList()
        End If
    End Sub

    Private Sub DgParts_ColumnHeaderMouseClick(sender As Object, e As DataGridViewCellMouseEventArgs)
        Dim clickedColumn = dgParts.Columns(e.ColumnIndex)
        If clickedColumn.SortMode = DataGridViewColumnSortMode.NotSortable Then Return

        Dim propName = clickedColumn.DataPropertyName
        If String.IsNullOrEmpty(propName) Then Return

        If _lastSortedColumn = propName Then
            _sortAscending = Not _sortAscending
        Else
            _sortAscending = True
            _lastSortedColumn = propName
        End If

        Select Case propName
            Case "StockNumber"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.StockNumber).ToList(), _masterPartsList.OrderByDescending(Function(x) x.StockNumber).ToList())
            Case "ModelStateName"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.ModelStateName).ToList(), _masterPartsList.OrderByDescending(Function(x) x.ModelStateName).ToList())
            Case "PartNumber"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.PartNumber).ToList(), _masterPartsList.OrderByDescending(Function(x) x.PartNumber).ToList())
            Case "Description"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.Description).ToList(), _masterPartsList.OrderByDescending(Function(x) x.Description).ToList())
            Case "Material"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.Material).ToList(), _masterPartsList.OrderByDescending(Function(x) x.Material).ToList())
            Case "Thickness"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.Thickness).ToList(), _masterPartsList.OrderByDescending(Function(x) x.Thickness).ToList())
            Case "Quantity"
                _masterPartsList = If(_sortAscending, _masterPartsList.OrderBy(Function(x) x.Quantity).ToList(), _masterPartsList.OrderByDescending(Function(x) x.Quantity).ToList())
        End Select

        RefreshDisplayList()
        clickedColumn.HeaderCell.SortGlyphDirection = If(_sortAscending, SortOrder.Ascending, SortOrder.Descending)
    End Sub

    Private Sub RefreshDisplayList()
        dgParts.SuspendLayout()
        _displayList.Clear()

        For Each master In _masterPartsList
            _displayList.Add(master)
            If master.IsExpanded Then
                For Each child In master.ChildParts
                    _displayList.Add(child)
                Next
            End If
        Next

        dgParts.ResumeLayout()
        dgParts.Refresh()
    End Sub

    Private Async Sub BtnFindParts_Click(sender As Object, e As EventArgs)
        btnFindParts.Enabled = False
        lblStatus.Text = "Buscando piezas de chapa en el Proyecto Activo..."
        _masterPartsList.Clear()

        Try
            Logger.Clear()
            Logger.Write("=== INICIO Buscar Piezas ===")

            Dim activeProject As Inv.DesignProject = _inventor.DesignProjectManager.ActiveDesignProject

            If activeProject IsNot Nothing AndAlso Not String.IsNullOrEmpty(activeProject.FullFileName) Then
                Dim projectFolder = System.IO.Path.GetDirectoryName(activeProject.FullFileName)
                _calculatedProjectCortesFolder = System.IO.Path.Combine(projectFolder, "03 - CORTES")
            Else
                Dim asmDoc = _service.GetActiveAssembly()
                If asmDoc IsNot Nothing AndAlso Not String.IsNullOrEmpty(asmDoc.FullFileName) Then
                    Dim asmFolder = System.IO.Path.GetDirectoryName(asmDoc.FullFileName)
                    _calculatedProjectCortesFolder = System.IO.Path.Combine(asmFolder, "03 - CORTES")
                Else
                    _calculatedProjectCortesFolder = ""
                End If
            End If

            If Not String.IsNullOrEmpty(_calculatedProjectCortesFolder) Then
                _service.Exporter.Settings.OutputFolder = _calculatedProjectCortesFolder
            End If

            Dim parts = Await Task.Run(Function() _service.FindAllSheetMetalParts())
            _masterPartsList = parts
            RefreshDisplayList()

            lblStatus.Text = $"Encontradas {_masterPartsList.Count} piezas principales de chapa."
            btnGenerateFlat.Enabled = True
            btnExport.Enabled = True
            btnExportWord.Enabled = True
            btnAutoFlip.Enabled = True

        Catch ex As Exception
            Logger.Write($"ERROR en BtnFindParts: {ex.Message}")
            MessageBox.Show(ex.Message, "Error de inicialización", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "Error buscando piezas"
        Finally
            btnFindParts.Enabled = True
        End Try
    End Sub

    Private Async Sub BtnGenerateFlat_Click(sender As Object, e As EventArgs)
        Dim selectedParts = GetSelectedParts()

        If selectedParts.Count = 0 Then
            MessageBox.Show("No hay ninguna pieza tildada en la columna 'Sel' para generar desarrollos.", "Atención", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        btnGenerateFlat.Enabled = False
        progBar.Visible = True
        lblStatus.Text = "Generando flat patterns..."

        Try
            Await Task.Run(Sub()
                               _service.GenerateFlatPatterns(selectedParts)
                               _service.GeneratePreviews(selectedParts, _tempFolder)
                           End Sub)

            dgParts.Refresh()
            lblStatus.Text = "Flat patterns generados"

        Catch ex As Exception
            MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            progBar.Visible = False
            btnGenerateFlat.Enabled = True
        End Try
    End Sub

    Private Sub BtnAutoFlip_Click(sender As Object, e As EventArgs)
        Try
            Dim selectedParts = GetSelectedParts()
            If selectedParts.Count = 0 Then
                MessageBox.Show("No hay ninguna pieza tildada en la columna 'Sel' para alinear.", "Atención", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            _service.AutoFlipFlatPatterns(selectedParts)
            lblStatus.Text = "Orientación aplicada"
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Async Sub BtnExport_Click(sender As Object, e As EventArgs)
        Dim selectedParts = GetSelectedParts()

        If selectedParts.Count = 0 Then
            MessageBox.Show("No hay ninguna pieza tildada en la columna 'Sel' para exportar.", "Atención", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        If String.IsNullOrEmpty(_service.Exporter.Settings.OutputFolder) Then
            Using fbd As New FolderBrowserDialog()
                fbd.Description = "Seleccionar carpeta de destino para los DXF"
                If fbd.ShowDialog() = DialogResult.OK Then
                    _service.Exporter.Settings.OutputFolder = fbd.SelectedPath
                Else
                    lblStatus.Text = "Exportación cancelada"
                    Return
                End If
            End Using
        End If

        btnExport.Enabled = False
        progBar.Visible = True
        lblStatus.Text = "Exportando a DXF..."
        Dim exportedCount As Integer = 0

        Try
            Await Task.Run(Sub()
                               Logger.Clear()
                               Logger.Write("========== INICIO EXPORTACION ==========")
                               Logger.Write($"Total piezas seleccionadas: {selectedParts.Count}")
                               Logger.Write($"Carpeta destino base: {_service.Exporter.Settings.OutputFolder}")

                               For Each part In selectedParts
                                   Logger.Write($"--- Procesando: {part.FileName} | Estado: {part.ModelStateName} ---")

                                   Try
                                       Dim folder = _service.Exporter.GetOutputFolder(part)
                                       Logger.Write($"  Carpeta subdirectorio: {folder}")

                                       If part.Espejado Then
                                           Dim fileNameDer = _service.Exporter.GenerateFileName(part, "_DER")
                                           Dim fullPathDer = System.IO.Path.Combine(folder, fileNameDer)
                                           Logger.Write($"  Exportando DER: {fullPathDer}")
                                           _service.Exporter.ExportToDxf(part, fullPathDer, mirror:=False)
                                           exportedCount += 1

                                           Dim fileNameIzq = _service.Exporter.GenerateFileName(part, "_IZQ")
                                           Dim fullPathIzq = System.IO.Path.Combine(folder, fileNameIzq)
                                           Logger.Write($"  Exportando IZQ: {fullPathIzq}")
                                           _service.Exporter.ExportToDxf(part, fullPathIzq, mirror:=True)
                                           exportedCount += 1
                                       Else
                                           Dim fileName = _service.Exporter.GenerateFileName(part)
                                           Dim fullPath = System.IO.Path.Combine(folder, fileName)
                                           Logger.Write($"  Ruta completa estándar: {fullPath}")
                                           _service.Exporter.ExportToDxf(part, fullPath, mirror:=False)
                                           exportedCount += 1
                                       End If

                                   Catch ex As Exception
                                       Logger.Write($"  ERROR exportando {part.FileName}: {ex.Message}")
                                   End Try
                               Next
                               Logger.Write($"========== FIN EXPORTACION: {exportedCount} archivos generados ==========")
                           End Sub)

            lblStatus.Text = $"Generados {exportedCount} archivos DXF."

            Dim result = MessageBox.Show(
                $"Generados {exportedCount} archivos DXF.{Environment.NewLine}¿Deseas abrir la carpeta de destino ahora?",
                "Exportación Completada",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information)

            If result = DialogResult.Yes AndAlso Directory.Exists(_service.Exporter.Settings.OutputFolder) Then
                System.Diagnostics.Process.Start("explorer.exe", _service.Exporter.Settings.OutputFolder)
            End If

            Me.Close()

        Catch ex As Exception
            MessageBox.Show($"Error durante la exportación: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "Error en la exportación."
        Finally
            btnExport.Enabled = True
        End Try
    End Sub

    Private Async Sub BtnExportWord_Click(sender As Object, e As EventArgs)
        Dim selectedParts = GetSelectedParts()
        If selectedParts.Count = 0 Then
            MessageBox.Show("No hay ninguna pieza tildada en la columna 'Sel' para el reporte.", "Atención", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        btnExportWord.Enabled = False
        lblStatus.Text = "Generando reporte Word..."

        Try
            Dim dialog = New SaveFileDialog With {
                .Filter = "Word Document (*.docx)|*.docx",
                .FileName = "SheetMetalReport.docx"
            }

            If dialog.ShowDialog() = DialogResult.OK Then
                Dim generator = New WordReportGenerator()
                Await Task.Run(Sub()
                                   generator.GenerateReport(dialog.FileName, selectedParts)
                               End Sub)
                MessageBox.Show("Reporte generado correctamente", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnExportWord.Enabled = True
            lblStatus.Text = "Listo"
        End Try
    End Sub

    Private Sub BtnSettings_Click(sender As Object, e As EventArgs)
        Dim frm = New Form With {.Text = "Settings", .Width = 600, .Height = 400, .StartPosition = FormStartPosition.CenterParent}
        frm.ShowDialog(Me)
    End Sub

    Private Function GetSelectedParts() As List(Of SheetMetalPart)
        Dim selected As New List(Of SheetMetalPart)()
        Dim addedIds As New HashSet(Of String)()

        For Each master In _masterPartsList
            If master.IsSelected Then
                If Not addedIds.Contains(master.UniqueId) Then
                    selected.Add(master)
                    addedIds.Add(master.UniqueId)
                End If

                For Each child In master.ChildParts
                    If Not addedIds.Contains(child.UniqueId) Then
                        selected.Add(child)
                        addedIds.Add(child.UniqueId)
                    End If
                Next
            End If
        Next

        Return selected
    End Function

    Private Sub DgParts_CurrentCellDirtyStateChanged(sender As Object, e As EventArgs)
        If dgParts.IsCurrentCellDirty AndAlso dgParts.CurrentCell.ColumnIndex = 0 Then
            dgParts.CommitEdit(DataGridViewDataErrorContexts.Commit)
        End If
    End Sub

    Private Sub Window_Closing(sender As Object, e As FormClosingEventArgs)
        Try
            If Directory.Exists(_tempFolder) Then Directory.Delete(_tempFolder, True)
        Catch
        End Try
    End Sub
End Class
