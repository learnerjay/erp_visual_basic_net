Imports Sistema.Entidades
Imports Sistema.Negocio
Imports Microsoft.Extensions.Logging

Public Class FrmTeamsWU
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		_logger.LogDebug(">>> Entering btnConnect_Click(sender={Sender},e={E})", sender, e)
        GetTokenWU()
		_logger.LogDebug("<<< Exiting btnConnect_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Public Sub GetTokenWU()
		_logger.LogDebug(">>> Entering GetTokenWU()")
        Dim cred As New AuthDto
        cred.UsuarioEmail = TxtUser.Text
		_logger.LogDebug("GetTokenWU(): cred.UsuarioEmail → {Arg0}", cred.UsuarioEmail)
		_logger.LogDebug("GetTokenWU(): cred.Password → {Arg0}", cred.Password)
		_logger.LogDebug("GetTokenWU(): cred.Client_secret → {Arg0}", cred.Client_secret)
		_logger.LogDebug("GetTokenWU(): cred.TeamsClientId → {Arg0}", cred.TeamsClientId)
		_logger.LogDebug("GetTokenWU(): v → {V}", v)
        cred.Password = TxtPassword.Text
        cred.Client_secret = txtSecret.Text
        cred.TeamsClientId = txtClientID.Text
        Dim v As String = OauthHelper.GetTeamsAuthorization(cred)
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		_logger.LogDebug("GetTokenWU(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting GetTokenWU()")
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		_logger.LogDebug(">>> Entering Button1_Click(sender={Sender},e={E})", sender, e)
        GetToken()
		_logger.LogDebug("<<< Exiting Button1_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Public Sub GetToken()
		_logger.LogDebug(">>> Entering GetToken()")
        Dim cred As New AuthDto
        cred.Client_secret = txtSecret.Text.Trim()
        cred.TeamsClientId = txtClientID.Text.Trim()
        Dim v As String = OauthHelper.GetTeamsAuthorizationWOAsync(cred)
		_logger.LogDebug("GetToken(): v → {V}", v)
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		_logger.LogDebug("GetToken(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting GetToken()")
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
		_logger.LogDebug(">>> Entering Button2_Click(sender={Sender},e={E})", sender, e)
        ClearFields()
		_logger.LogDebug("<<< Exiting Button2_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ClearFields()
		_logger.LogDebug(">>> Entering ClearFields()")
		_logger.LogDebug("ClearFields(): txtPath.Text → {Arg0}", txtPath.Text)
        txtPath.Text = String.Empty
        'TxtUser.Text = String.Empty
        'TxtPassword.Text = String.Empty
        txt_result.Text = String.Empty
		_logger.LogDebug("ClearFields(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting ClearFields()")
    End Sub
End Class