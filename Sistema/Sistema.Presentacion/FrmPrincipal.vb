Imports Microsoft.Extensions.Logging
Imports System.Windows.Forms

Public Class FrmPrincipal
    Private _IdUsuario As String
    Private _IdRol As String
    Private _Rol As String
    Private _Nombre As String
    Private Sub ShowNewForm(ByVal sender As Object, ByVal e As EventArgs) Handles NewWindowToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ShowNewForm(sender={0},e={1})", sender, e))
        ' Create a new instance of the child form.
        Dim ChildForm As New System.Windows.Forms.Form
        ' Make it a child of this MDI form before showing it.
        ChildForm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ShowNewForm(sender={0},e={1}): ChildForm.MdiParent → {2}", sender, e, ChildForm.MdiParent))

        m_ChildFormNumber += 1
        ChildForm.Text = "Window " & m_ChildFormNumber
		System.Diagnostics.Trace.WriteLine(String.Format("ShowNewForm(sender={0},e={1}): ChildForm.Text → {2}", sender, e, ChildForm.Text))

        ChildForm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ShowNewForm(sender={0},e={1})", sender, e))
    End Sub

    Private Sub OpenFile(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering OpenFile(sender={0},e={1})", sender, e))
        Dim OpenFileDialog As New OpenFileDialog
        OpenFileDialog.InitialDirectory = My.Computer.FileSystem.SpecialDirectories.MyDocuments
		System.Diagnostics.Trace.WriteLine(String.Format("OpenFile(sender={0},e={1}): OpenFileDialog.InitialDirectory → {2}", sender, e, OpenFileDialog.InitialDirectory))
        OpenFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"
        If (OpenFileDialog.ShowDialog(Me) = System.Windows.Forms.DialogResult.OK) Then
            Dim FileName As String = OpenFileDialog.FileName
            ' TODO: Add code here to open the file.
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting OpenFile(sender={0},e={1})", sender, e))
    End Sub

    Private Sub SaveAsToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering SaveAsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim SaveFileDialog As New SaveFileDialog
        SaveFileDialog.InitialDirectory = My.Computer.FileSystem.SpecialDirectories.MyDocuments
		System.Diagnostics.Trace.WriteLine(String.Format("SaveAsToolStripMenuItem_Click(sender={0},e={1}): SaveFileDialog.InitialDirectory → {2}", sender, e, SaveFileDialog.InitialDirectory))
        SaveFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"

        If (SaveFileDialog.ShowDialog(Me) = System.Windows.Forms.DialogResult.OK) Then
            Dim FileName As String = SaveFileDialog.FileName
            ' TODO: Add code here to save the current contents of the form to a file.
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting SaveAsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub


    Private Sub ExitToolsStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ExitToolsStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.Close()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ExitToolsStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CutToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering CutToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
		System.Diagnostics.Trace.WriteLine(String.Format("CutToolStripMenuItem_Click(sender={0},e={1}): query {2} took {3} ms", sender, e, "' Use My.Computer.Clipboard to insert the selected text or images into the clipboard", __sw.ElapsedMilliseconds))
        ' Use My.Computer.Clipboard to insert the selected text or images into the clipboard
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting CutToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CopyToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering CopyToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
		System.Diagnostics.Trace.WriteLine(String.Format("CopyToolStripMenuItem_Click(sender={0},e={1}): query {2} took {3} ms", sender, e, "' Use My.Computer.Clipboard to insert the selected text or images into the clipboard", __sw.ElapsedMilliseconds))
        ' Use My.Computer.Clipboard to insert the selected text or images into the clipboard
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting CopyToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub PasteToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering PasteToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        'Use My.Computer.Clipboard.GetText() or My.Computer.Clipboard.GetData to retrieve information from the clipboard.
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting PasteToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ToolBarToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ToolBarToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ToolBarToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.ToolStrip.Visible = Me.ToolBarToolStripMenuItem.Checked
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ToolBarToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub StatusBarToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles StatusBarToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering StatusBarToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.StatusStrip.Visible = Me.StatusBarToolStripMenuItem.Checked
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting StatusBarToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CascadeToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles CascadeToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering CascadeToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.LayoutMdi(MdiLayout.Cascade)
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting CascadeToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TileVerticalToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles TileVerticalToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TileVerticalToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.LayoutMdi(MdiLayout.TileVertical)
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TileVerticalToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TileHorizontalToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles TileHorizontalToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TileHorizontalToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.LayoutMdi(MdiLayout.TileHorizontal)
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TileHorizontalToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ArrangeIconsToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ArrangeIconsToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ArrangeIconsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Me.LayoutMdi(MdiLayout.ArrangeIcons)
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ArrangeIconsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CloseAllToolStripMenuItem_Click(ByVal sender As Object, ByVal e As EventArgs) Handles CloseAllToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering CloseAllToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        ' Close all child forms of the parent.
        For Each ChildForm As Form In Me.MdiChildren
            ChildForm.Close()
        Next
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting CloseAllToolStripMenuItem_Click(sender={0},e={1})", sender, e))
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
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmPrincipal_Load(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): TsBarraInferior.Text → {2}", sender, e, TsBarraInferior.Text))
        TsBarraInferior.Text = "Desarrollado por Raúl Armas, Usuario: " & Me.Nombre
        'MsgBox("Bienvenido " & Me.Nombre, vbOKOnly + vbInformation, "Bienvenido al Sistema")
        If (Me.Rol = "Administrador") Then
            MnuAlmacen.Enabled = True
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): MnuAlmacen.Enabled → {2}", sender, e, MnuAlmacen.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): MnuIngresos.Enabled → {2}", sender, e, MnuIngresos.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): MnuVentas.Enabled → {2}", sender, e, MnuVentas.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): MnuAcceso.Enabled → {2}", sender, e, MnuAcceso.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): MnuConsultas.Enabled → {2}", sender, e, MnuConsultas.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): TsCompras.Enabled → {2}", sender, e, TsCompras.Enabled))
			System.Diagnostics.Trace.WriteLine(String.Format("FrmPrincipal_Load(sender={0},e={1}): TsVentas.Enabled → {2}", sender, e, TsVentas.Enabled))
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
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmPrincipal_Load(sender={0},e={1})", sender, e))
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
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering RolesToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmRol
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("RolesToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting RolesToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub UsuariosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles UsuariosToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering UsuariosToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmUsuario
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("UsuariosToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting UsuariosToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub MnuSalir_Click(sender As Object, e As EventArgs) Handles MnuSalir.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering MnuSalir_Click(sender={0},e={1})", sender, e))
        If (MsgBox("Estas seguro de salir del sistema?", vbYesNo + vbQuestion, "Sistema") = vbYes) Then
            End
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting MnuSalir_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub FrmPrincipal_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmPrincipal_FormClosing(sender={0},e={1})", sender, e))
        End
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmPrincipal_FormClosing(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ProveedoresToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ProveedoresToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ProveedoresToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmProveedor
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ProveedoresToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ProveedoresToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ClientesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ClientesToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ClientesToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmCliente
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ClientesToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ClientesToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ComprasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ComprasToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ComprasToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmIngreso
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ComprasToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ComprasToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub VentasToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles VentasToolStripMenuItem1.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering VentasToolStripMenuItem1_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmVenta
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("VentasToolStripMenuItem1_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting VentasToolStripMenuItem1_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ConsultaVentasToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ConsultaVentasToolStripMenuItem.Click
        Dim frm As New FrmConsultaVentas
        frm.MdiParent = Me
        frm.Show()
    End Sub

    Private Sub TsVentas_Click(sender As Object, e As EventArgs) Handles TsVentas.Click
        Dim frm As New FrmVenta With {
            .MdiParent = Me
        }
        frm.Show()
    End Sub

    Private Sub TsCompras_Click(sender As Object, e As EventArgs) Handles TsCompras.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TsCompras_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmIngreso
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("TsCompras_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TsCompras_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ReadCSVToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ReadCSVToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ReadCSVToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmCSV
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ReadCSVToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ReadCSVToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub JustifyTextToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles JustifyTextToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering JustifyTextToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmvbCr
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("JustifyTextToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting JustifyTextToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub S1ToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles S1ToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering S1ToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmShell
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("S1ToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting S1ToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub LDAPToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles LDAPToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering LDAPToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmAD
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("LDAPToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting LDAPToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub HelpMenu_Click(sender As Object, e As EventArgs) Handles HelpMenu.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering HelpMenu_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting HelpMenu_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub NewMailToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles NewMailToolStripMenuItem.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering NewMailToolStripMenuItem_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting NewMailToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub APIToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles APIToolStripMenuItem.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering APIToolStripMenuItem_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting APIToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub AccessToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles AccessToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering AccessToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmTeamsWU
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("AccessToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting AccessToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CalendarsToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CalendarsToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering CalendarsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmCalendarGoogle2
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("CalendarsToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting CalendarsToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ServerToServerOauthToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ServerToServerOauthToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ServerToServerOauthToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmAPI_OauthSS
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("ServerToServerOauthToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ServerToServerOauthToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub JWTToolStripMenuItem1_Click(sender As Object, e As EventArgs) Handles JWTToolStripMenuItem1.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering JWTToolStripMenuItem1_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmGoogleCalendar
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("JWTToolStripMenuItem1_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting JWTToolStripMenuItem1_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub IndexToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles IndexToolStripMenuItem.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering IndexToolStripMenuItem_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting IndexToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub SophosToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SophosToolStripMenuItem.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering SophosToolStripMenuItem_Click(sender={0},e={1})", sender, e))
        Dim frm As New FrmSophos
        frm.MdiParent = Me
		System.Diagnostics.Trace.WriteLine(String.Format("SophosToolStripMenuItem_Click(sender={0},e={1}): frm.MdiParent → {2}", sender, e, frm.MdiParent))
        frm.Show()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting SophosToolStripMenuItem_Click(sender={0},e={1})", sender, e))
    End Sub
End Class
