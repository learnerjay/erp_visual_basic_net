Imports Microsoft.Extensions.Logging
﻿Imports System.Windows.Forms

Public Class FrmPrincipal
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private _IdUsuario As String
    Private _IdRol As String
    Private _Rol As String
    Private _Nombre As String
    Private Sub ShowNewForm(ByVal sender As Object, ByVal e As EventArgs) Handles NewWindowToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ShowNewForm(sender={Sender},e={E})", sender, e)
        ' Create a new instance of the child form.
        Dim ChildForm As New System.Windows.Forms.Form
        ' Make it a child of this MDI form before showing it.
        ChildForm.MdiParent = Me
		_logger.LogDebug("ShowNewForm(sender={Sender},e={E}): ChildForm.MdiParent → {Arg2}", sender, e, ChildForm.MdiParent)

        m_ChildFormNumber += 1
        ChildForm.Text = "Window " & m_ChildFormNumber
		_logger.LogDebug("ShowNewForm(sender={Sender},e={E}): ChildForm.Text → {Arg2}", sender, e, ChildForm.Text)

        ChildForm.Show()
		_logger.LogDebug("<<< Exiting ShowNewForm(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub OpenFile(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering OpenFile(sender={Sender},e={E})", sender, e)
        Dim OpenFileDialog As New OpenFileDialog
        OpenFileDialog.InitialDirectory = My.Computer.FileSystem.SpecialDirectories.MyDocuments
		_logger.LogDebug("OpenFile(sender={Sender},e={E}): OpenFileDialog.InitialDirectory → {Arg2}", sender, e, OpenFileDialog.InitialDirectory)
        OpenFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"
        If (OpenFileDialog.ShowDialog(Me) = System.Windows.Forms.DialogResult.OK) Then
            Dim FileName As String = OpenFileDialog.FileName
            ' TODO: Add code here to open the file.
        End If
		_logger.LogDebug("<<< Exiting OpenFile(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub SaveAsToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering SaveAsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim SaveFileDialog As New SaveFileDialog
        SaveFileDialog.InitialDirectory = My.Computer.FileSystem.SpecialDirectories.MyDocuments
		_logger.LogDebug("SaveAsToolStripMenuItem_Click(sender={Sender},e={E}): SaveFileDialog.InitialDirectory → {Arg2}", sender, e, SaveFileDialog.InitialDirectory)
        SaveFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"

        If (SaveFileDialog.ShowDialog(Me) = System.Windows.Forms.DialogResult.OK) Then
            Dim FileName As String = SaveFileDialog.FileName
            ' TODO: Add code here to save the current contents of the form to a file.
        End If
		_logger.LogDebug("<<< Exiting SaveAsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Private Sub ExitToolsStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering ExitToolsStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.Close()
		_logger.LogDebug("<<< Exiting ExitToolsStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CutToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering CutToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
		_logger.LogInformation("CutToolStripMenuItem_Click(sender={Sender},e={E}): query {Op} took {Ms} ms", sender, e, "' Use My.Computer.Clipboard to insert the selected text or images into the clipboard", __sw.ElapsedMilliseconds)
        ' Use My.Computer.Clipboard to insert the selected text or images into the clipboard
		_logger.LogDebug("<<< Exiting CutToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CopyToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering CopyToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
		_logger.LogInformation("CopyToolStripMenuItem_Click(sender={Sender},e={E}): query {Op} took {Ms} ms", sender, e, "' Use My.Computer.Clipboard to insert the selected text or images into the clipboard", __sw.ElapsedMilliseconds)
        ' Use My.Computer.Clipboard to insert the selected text or images into the clipboard
		_logger.LogDebug("<<< Exiting CopyToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub PasteToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		_logger.LogDebug(">>> Entering PasteToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        'Use My.Computer.Clipboard.GetText() or My.Computer.Clipboard.GetData to retrieve information from the clipboard.
		_logger.LogDebug("<<< Exiting PasteToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ToolBarToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ToolBarToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ToolBarToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.ToolStrip.Visible = Me.ToolBarToolStripMenuItem.Checked
		_logger.LogDebug("<<< Exiting ToolBarToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub StatusBarToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles StatusBarToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering StatusBarToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.StatusStrip.Visible = Me.StatusBarToolStripMenuItem.Checked
		_logger.LogDebug("<<< Exiting StatusBarToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CascadeToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles CascadeToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering CascadeToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.LayoutMdi(MdiLayout.Cascade)
		_logger.LogDebug("<<< Exiting CascadeToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TileVerticalToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles TileVerticalToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering TileVerticalToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.LayoutMdi(MdiLayout.TileVertical)
		_logger.LogDebug("<<< Exiting TileVerticalToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TileHorizontalToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles TileHorizontalToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering TileHorizontalToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.LayoutMdi(MdiLayout.TileHorizontal)
		_logger.LogDebug("<<< Exiting TileHorizontalToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ArrangeIconsToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ArrangeIconsToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ArrangeIconsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Me.LayoutMdi(MdiLayout.ArrangeIcons)
		_logger.LogDebug("<<< Exiting ArrangeIconsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CloseAllToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles CloseAllToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering CloseAllToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        ' Close all child forms of the parent.
        For Each ChildForm As Form In Me.MdiChildren
            ChildForm.Close()
        Next
		_logger.LogDebug("<<< Exiting CloseAllToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private m_ChildFormNumber As Integer

    Public Property IdUsuario As String
        Get
            Return _IdUsuario
        End Get
        Set(value As String)
            _IdUsuario = value
        End Set
    End Property

    Public Property IdRol As String
        Get
            Return _IdRol
        End Get
        Set(value As String)
            _IdRol = value
        End Set
    End Property

    Public Property Rol As String
        Get
            Return _Rol
        End Get
        Set(value As String)
            _Rol = value
        End Set
    End Property

    Public Property Nombre As String
        Get
            Return _Nombre
        End Get
        Set(value As String)
            _Nombre = value
        End Set
    End Property

    Private Sub FrmPrincipal_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmPrincipal_Load(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): TsBarraInferior.Text → {Arg2}", sender, e, TsBarraInferior.Text)
        TsBarraInferior.Text = "Desarrollado por Raúl Armas, Usuario: " & Me.Nombre
        'MsgBox("Bienvenido " & Me.Nombre, vbOKOnly + vbInformation, "Bienvenido al Sistema")
        If (Me.Rol = "Administrador") Then
            MnuAlmacen.Enabled = True
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): MnuAlmacen.Enabled → {Arg2}", sender, e, MnuAlmacen.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): MnuIngresos.Enabled → {Arg2}", sender, e, MnuIngresos.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): MnuVentas.Enabled → {Arg2}", sender, e, MnuVentas.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): MnuAcceso.Enabled → {Arg2}", sender, e, MnuAcceso.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): MnuConsultas.Enabled → {Arg2}", sender, e, MnuConsultas.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): TsCompras.Enabled → {Arg2}", sender, e, TsCompras.Enabled)
			_logger.LogDebug("FrmPrincipal_Load(sender={Sender},e={E}): TsVentas.Enabled → {Arg2}", sender, e, TsVentas.Enabled)
            MnuIngresos.Enabled = True
            MnuVentas.Enabled = True
            MnuAcceso.Enabled = True
            MnuConsultas.Enabled = True
            TsCompras.Enabled = True
            TsVentas.Enabled = True
        ElseIf (Me.Rol = "Almacenero") Then
            MnuAlmacen.Enabled = True
            MnuIngresos.Enabled = True
            MnuVentas.Enabled = False
            MnuAcceso.Enabled = False
            MnuConsultas.Enabled = False
            TsCompras.Enabled = True
            TsVentas.Enabled = False
        ElseIf (Me.Rol = "Vendedor") Then
            MnuAlmacen.Enabled = False
            MnuIngresos.Enabled = False
            MnuVentas.Enabled = True
            MnuAcceso.Enabled = False
            MnuConsultas.Enabled = False
            TsCompras.Enabled = False
            TsVentas.Enabled = True
        Else
            MnuAlmacen.Enabled = False
            MnuIngresos.Enabled = False
            MnuVentas.Enabled = False
            MnuAcceso.Enabled = False
            MnuConsultas.Enabled = False
            TsCompras.Enabled = False
            TsVentas.Enabled = False
        End If
		_logger.LogDebug("<<< Exiting FrmPrincipal_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CategoríasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CategoríasToolStripMenuItem.Click
        Dim frm As New FrmCategoria
        frm.MdiParent = Me
        frm.Show()
    End Sub

    Private Sub ArtículosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ArtículosToolStripMenuItem.Click
        Dim frm As New FrmArticulo
        frm.MdiParent = Me
        frm.Show()
    End Sub

    Private Sub RolesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles RolesToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering RolesToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmRol
        frm.MdiParent = Me
		_logger.LogDebug("RolesToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting RolesToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub UsuariosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles UsuariosToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering UsuariosToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmUsuario
        frm.MdiParent = Me
		_logger.LogDebug("UsuariosToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting UsuariosToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub MnuSalir_Click(sender As Object, e As EventArgs) Handles MnuSalir.Click
		_logger.LogDebug(">>> Entering MnuSalir_Click(sender={Sender},e={E})", sender, e)
        If (MsgBox("Estas seguro de salir del sistema?", vbYesNo + vbQuestion, "Sistema") = vbYes) Then
            End
        End If
		_logger.LogDebug("<<< Exiting MnuSalir_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub FrmPrincipal_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
		_logger.LogDebug(">>> Entering FrmPrincipal_FormClosing(sender={Sender},e={E})", sender, e)
        End
		_logger.LogDebug("<<< Exiting FrmPrincipal_FormClosing(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ProveedoresToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ProveedoresToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ProveedoresToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmProveedor
        frm.MdiParent = Me
		_logger.LogDebug("ProveedoresToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting ProveedoresToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ClientesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ClientesToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ClientesToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmCliente
        frm.MdiParent = Me
		_logger.LogDebug("ClientesToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting ClientesToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ComprasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ComprasToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ComprasToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmIngreso
        frm.MdiParent = Me
		_logger.LogDebug("ComprasToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting ComprasToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub VentasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles VentasToolStripMenuItem1.Click
		_logger.LogDebug(">>> Entering VentasToolStripMenuItem1_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmVenta
        frm.MdiParent = Me
		_logger.LogDebug("VentasToolStripMenuItem1_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting VentasToolStripMenuItem1_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ConsultaVentasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ConsultaVentasToolStripMenuItem.Click
        Dim frm As New FrmConsultaVentas
        frm.MdiParent = Me
        frm.Show()
		_logger.LogDebug(">>> Entering ConsultaVentasToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TsVentas_Click(sender As Object, e As EventArgs) Handles TsVentas.Click
        Dim frm As New FrmVenta With {
            .MdiParent = Me
        }
        frm.Show()
    End Sub

    Private Sub TsCompras_Click(sender As Object, e As EventArgs) Handles TsCompras.Click
		_logger.LogDebug(">>> Entering TsCompras_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmIngreso
        frm.MdiParent = Me
		_logger.LogDebug("TsCompras_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting TsCompras_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ReadCSVToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ReadCSVToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ReadCSVToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmCSV
        frm.MdiParent = Me
		_logger.LogDebug("ReadCSVToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting ReadCSVToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub JustifyTextToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles JustifyTextToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering JustifyTextToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmvbCr
        frm.MdiParent = Me
		_logger.LogDebug("JustifyTextToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting JustifyTextToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub S1ToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles S1ToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering S1ToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmShell
        frm.MdiParent = Me
		_logger.LogDebug("S1ToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting S1ToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub LDAPToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles LDAPToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering LDAPToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmAD
        frm.MdiParent = Me
		_logger.LogDebug("LDAPToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting LDAPToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub HelpMenu_Click(sender As Object, e As EventArgs) Handles HelpMenu.Click
	_logger.LogDebug(">>> Entering HelpMenu_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting HelpMenu_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub NewMailToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles NewMailToolStripMenuItem.Click
	_logger.LogDebug(">>> Entering NewMailToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting NewMailToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub APIToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles APIToolStripMenuItem.Click
	_logger.LogDebug(">>> Entering APIToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting APIToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub AccessToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles AccessToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering AccessToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmTeamsWU
        frm.MdiParent = Me
		_logger.LogDebug("AccessToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting AccessToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub CalendarsToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CalendarsToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering CalendarsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmCalendarGoogle2
        frm.MdiParent = Me
		_logger.LogDebug("CalendarsToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting CalendarsToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ServerToServerOauthToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ServerToServerOauthToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering ServerToServerOauthToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmAPI_OauthSS
        frm.MdiParent = Me
		_logger.LogDebug("ServerToServerOauthToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting ServerToServerOauthToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub JWTToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles JWTToolStripMenuItem1.Click
		_logger.LogDebug(">>> Entering JWTToolStripMenuItem1_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmGoogleCalendar
        frm.MdiParent = Me
		_logger.LogDebug("JWTToolStripMenuItem1_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting JWTToolStripMenuItem1_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub IndexToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles IndexToolStripMenuItem.Click
	_logger.LogDebug(">>> Entering IndexToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting IndexToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub SophosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SophosToolStripMenuItem.Click
		_logger.LogDebug(">>> Entering SophosToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
        Dim frm As New FrmSophos
        frm.MdiParent = Me
		_logger.LogDebug("SophosToolStripMenuItem_Click(sender={Sender},e={E}): frm.MdiParent → {Arg2}", sender, e, frm.MdiParent)
        frm.Show()
		_logger.LogDebug("<<< Exiting SophosToolStripMenuItem_Click(sender={Sender},e={E})", sender, e)
    End Sub
End Class
