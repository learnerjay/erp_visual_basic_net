Imports Microsoft.Extensions.Logging
Public Class FrmLogin
    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCancelar_Click(sender={0},e={1})", sender, e))
        End
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCancelar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnAcceder_Click(sender As Object, e As EventArgs) Handles BtnAcceder.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnAcceder_Click(sender={0},e={1})", sender, e))
        Try
            Login()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnAcceder_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnAcceder_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub FrmLogin_KeyDown(sender As Object, e As KeyEventArgs) Handles MyBase.KeyDown
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmLogin_KeyDown(sender={0},e={1})", sender, e))
        If e.KeyCode = Keys.Enter Then
            Login()
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmLogin_KeyDown(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Login()
		System.Diagnostics.Trace.WriteLine(">>> Entering Login()")
        Dim Email As String, Clave As String
        Dim Obj As New Entidades.Usuario
        Dim Neg As New Negocio.NUsuario
        Email = TxtEmail.Text.Trim()
		System.Diagnostics.Trace.WriteLine(String.Format("Login(): Email → {0}", Email))
		System.Diagnostics.Trace.WriteLine(String.Format("Login(): Clave → {0}", Clave))
		System.Diagnostics.Trace.WriteLine(String.Format("Login(): Obj → {0}", Obj))
        Clave = TxtClave.Text.Trim()
        Obj = Neg.Login(Email, Clave)
        If (Obj Is Nothing) Then
            MsgBox("No existe un usuario con ese email o clave", vbOKOnly + vbCritical, "Datos incorrectos")
        Else
            If (Obj.Estado = False) Then
                MsgBox("El usuario no esta activo", vbOKOnly + vbCritical, "Usuario no tiene acceso")
            Else
                Me.Hide()
                FrmPrincipal.IdUsuario = Obj.IdUsuario
				System.Diagnostics.Trace.WriteLine(String.Format("Login(): FrmPrincipal.IdUsuario → {0}", FrmPrincipal.IdUsuario))
				System.Diagnostics.Trace.WriteLine(String.Format("Login(): Variables.IdUsuario → {0}", Variables.IdUsuario))
				System.Diagnostics.Trace.WriteLine(String.Format("Login(): FrmPrincipal.IdRol → {0}", FrmPrincipal.IdRol))
				System.Diagnostics.Trace.WriteLine(String.Format("Login(): FrmPrincipal.Rol → {0}", FrmPrincipal.Rol))
				System.Diagnostics.Trace.WriteLine(String.Format("Login(): FrmPrincipal.Nombre → {0}", FrmPrincipal.Nombre))
                Variables.IdUsuario = Obj.IdUsuario
                FrmPrincipal.IdRol = Obj.IdRol
                FrmPrincipal.Rol = Obj.Rol
                FrmPrincipal.Nombre = Obj.Nombre
                FrmPrincipal.Show()
            End If
        End If
		System.Diagnostics.Trace.WriteLine("<<< Exiting Login()")
    End Sub

    Private Sub TxtClave_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtClave.KeyDown
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TxtClave_KeyDown(sender={0},e={1})", sender, e))
        If e.KeyCode = Keys.Enter Then
            Login()
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TxtClave_KeyDown(sender={0},e={1})", sender, e))
    End Sub

    Private Sub FrmLogin_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmLogin_Load(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("FrmLogin_Load(sender={0},e={1}): TxtEmail.Text → {2}", sender, e, TxtEmail.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("FrmLogin_Load(sender={0},e={1}): TxtClave.Text → {2}", sender, e, TxtClave.Text))
        TxtEmail.Text = "raul.armas@unmsm.edu.pe"
        TxtClave.Text = "123"
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmLogin_Load(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TxtClave_TextChanged(sender As Object, e As EventArgs) Handles TxtClave.TextChanged
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TxtClave_TextChanged(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TxtClave_TextChanged(sender={0},e={1})", sender, e))
    End Sub
End Class