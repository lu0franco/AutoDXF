Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports Inventor
Imports Inv = Inventor

<Guid("a6f1628c-37b6-4684-b96f-928c545a7374")>
<ComVisible(True)>
Public Class AutoDXFAddIn
    Implements Inv.ApplicationAddInServer

    Private _inventor As Inv.Application
    Private _btnMain As Inv.ButtonDefinition
    Private _mainWindow As MainWindow

    Public Sub Activate(addInSiteObject As Inv.ApplicationAddInSite, firstTime As Boolean) Implements Inv.ApplicationAddInServer.Activate
        _inventor = addInSiteObject.Application

        ' Buscar el ribbon apropiado (ZeroDoc = sin documento, Assembly = ensamblaje, etc.)
        Dim ribbon As Inventor.Ribbon = Nothing
        Dim tab As Inventor.RibbonTab = Nothing

        ' Intentar encontrar el tab "TECNICA" en cualquier ribbon disponible
        For Each r As Inventor.Ribbon In _inventor.UserInterfaceManager.Ribbons
            For Each t As Inventor.RibbonTab In r.RibbonTabs
                If t.DisplayName = "TECNICA" OrElse t.InternalName = "TECNICA" Then
                    ribbon = r
                    tab = t
                    Exit For
                End If
            Next
            If tab IsNot Nothing Then Exit For
        Next

        ' Si no lo encontró, usar Assembly como fallback
        If tab Is Nothing Then
            ribbon = _inventor.UserInterfaceManager.Ribbons("Assembly")
            tab = ribbon.RibbonTabs("id_TabTools")
        End If

        ' Buscar panel "AUTOMATIZACION" o crearlo
        Dim panel As Inventor.RibbonPanel = Nothing
        For Each p As Inventor.RibbonPanel In tab.RibbonPanels
            If p.DisplayName = "AUTOMATIZACION" OrElse p.InternalName = "AUTOMATIZACION" Then
                panel = p
                Exit For
            End If
        Next

        If panel Is Nothing Then
            panel = tab.RibbonPanels.Add("AutoDXF", "AutoDXFPanel", System.Guid.NewGuid().ToString())
        End If

        _btnMain = _inventor.CommandManager.ControlDefinitions.AddButtonDefinition(
        "AutoDXF Export",
        "AutoDXFMainCmd",
        Inv.CommandTypesEnum.kNonShapeEditCmdType,
        "", "", "",
        Nothing, Nothing)

        AddHandler _btnMain.OnExecute, AddressOf BtnMain_OnExecute
        panel.CommandControls.AddButton(_btnMain, True)

        ' Agregar esto en Activate para debug:
        For Each r As Inventor.Ribbon In _inventor.UserInterfaceManager.Ribbons
            Debug.Print("Ribbon: " & r.InternalName)
            For Each t As Inventor.RibbonTab In r.RibbonTabs
                Debug.Print("  Tab: " & t.InternalName & " | Display: " & t.DisplayName)
                For Each p As Inventor.RibbonPanel In t.RibbonPanels
                    Debug.Print("    Panel: " & p.InternalName & " | Display: " & p.DisplayName)
                Next
            Next
        Next
    End Sub

    Private Sub BtnMain_OnExecute(context As Inv.NameValueMap)
        If _mainWindow Is Nothing OrElse _mainWindow.IsDisposed Then
            _mainWindow = New MainWindow(_inventor)
            _mainWindow.Show()
        Else
            _mainWindow.Activate()
        End If
    End Sub

    Public Sub Deactivate() Implements Inv.ApplicationAddInServer.Deactivate
        If _btnMain IsNot Nothing Then
            RemoveHandler _btnMain.OnExecute, AddressOf BtnMain_OnExecute
            _btnMain.Delete()
        End If

        If _mainWindow IsNot Nothing Then
            _mainWindow.Close()
            _mainWindow = Nothing
        End If
    End Sub

    Public Sub ExecuteCommand(commandID As Integer) Implements Inv.ApplicationAddInServer.ExecuteCommand
    End Sub

    Public ReadOnly Property Automation As Object Implements Inv.ApplicationAddInServer.Automation
        Get
            Return Nothing
        End Get
    End Property
End Class

''' <summary>
''' Wrapper para que el Form de WinForms sea modal respecto a Inventor
''' </summary>
Public Class WindowWrapper
    Implements IWin32Window
    Private ReadOnly _hwnd As IntPtr
    Public Sub New(hwnd As IntPtr)
        _hwnd = hwnd
    End Sub
    Public ReadOnly Property Handle As IntPtr Implements IWin32Window.Handle
        Get
            Return _hwnd
        End Get
    End Property
End Class