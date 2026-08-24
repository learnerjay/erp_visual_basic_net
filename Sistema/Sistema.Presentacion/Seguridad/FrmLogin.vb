Imports Microsoft.Extensions.Logging
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
﻿Public Class FrmLogin
    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		_logger.LogDebug(">>> Entering BtnCancelar_Click(sender={Sender},e={E})", sender, e)
        End
		_logger.LogDebug("<<< Exiting BtnCancelar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnAcceder_Click(sender As Object, e As EventArgs) Handles BtnAcceder.Click
		_logger.LogDebug(">>> Entering BtnAcceder_Click(sender={Sender},e={E})", sender, e)
        Try
            Login()
        Catch ex As Exception
			_logger.LogError("Exception in BtnAcceder_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting BtnAcceder_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub FrmLogin_KeyDown(sender As Object, e As KeyEventArgs) Handles MyBase.KeyDown
		_logger.LogDebug(">>> Entering FrmLogin_KeyDown(sender={Sender},e={E})", sender, e)
        If e.KeyCode = Keys.Enter Then
            Login()
        End If
		_logger.LogDebug("<<< Exiting FrmLogin_KeyDown(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Login()
		_logger.LogDebug(">>> Entering Login()")
        Dim Email As String, Clave As String
        Dim Obj As New Entidades.Usuario
        Dim Neg As New Negocio.NUsuario
        Email = TxtEmail.Text.Trim()
		_logger.LogDebug("Login(): Email → {Email}", Email)
		_logger.LogDebug("Login(): Clave → {Clave}", Clave)
		_logger.LogDebug("Login(): Obj → {Obj}", Obj)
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
				_logger.LogDebug("Login(): FrmPrincipal.IdUsuario → {Arg0}", FrmPrincipal.IdUsuario)
				_logger.LogDebug("Login(): Variables.IdUsuario → {Arg0}", Variables.IdUsuario)
				_logger.LogDebug("Login(): FrmPrincipal.IdRol → {Arg0}", FrmPrincipal.IdRol)
				_logger.LogDebug("Login(): FrmPrincipal.Rol → {Arg0}", FrmPrincipal.Rol)
				_logger.LogDebug("Login(): FrmPrincipal.Nombre → {Arg0}", FrmPrincipal.Nombre)
                Variables.IdUsuario = Obj.IdUsuario
                FrmPrincipal.IdRol = Obj.IdRol
                FrmPrincipal.Rol = Obj.Rol
                FrmPrincipal.Nombre = Obj.Nombre
                FrmPrincipal.Show()
            End If
        End If
		_logger.LogDebug("<<< Exiting Login()")
    End Sub

    Private Sub TxtClave_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtClave.KeyDown
		_logger.LogDebug(">>> Entering TxtClave_KeyDown(sender={Sender},e={E})", sender, e)
        If e.KeyCode = Keys.Enter Then
            Login()
        End If
		_logger.LogDebug("<<< Exiting TxtClave_KeyDown(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub FrmLogin_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmLogin_Load(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("FrmLogin_Load(sender={Sender},e={E}): TxtEmail.Text → {Arg2}", sender, e, TxtEmail.Text)
		_logger.LogDebug("FrmLogin_Load(sender={Sender},e={E}): TxtClave.Text → {Arg2}", sender, e, TxtClave.Text)
        TxtEmail.Text = "raul.armas@unmsm.edu.pe"
        TxtClave.Text = "123"
		_logger.LogDebug("<<< Exiting FrmLogin_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TxtClave_TextChanged(sender As Object, e As EventArgs) Handles TxtClave.TextChanged
	_logger.LogDebug(">>> Entering TxtClave_TextChanged(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting TxtClave_TextChanged(sender={Sender},e={E})", sender, e)
    End Sub
End Class