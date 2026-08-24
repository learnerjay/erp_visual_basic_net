Imports Microsoft.Extensions.Logging
﻿Imports Sistema.Negocio

Public Class FrmAPI_OauthSS
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		_logger.LogDebug(">>> Entering btnConnect_Click(sender={Sender},e={E})", sender, e)
        GetToken()
		_logger.LogDebug("<<< Exiting btnConnect_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Public Sub GetToken()
		_logger.LogDebug(">>> Entering GetToken()")
		_logger.LogDebug("GetToken(): v → {V}", v)
        'For async :  Dim v As String = Await OauthHelper.GetTokenOauthServerToServer() 'async method , it forces to make async this method
        'Dim oa As New OauthHelper  'with delegate
        Dim v As String = OauthHelper.GetTokenOauthServerToServer()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		_logger.LogDebug("GetToken(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting GetToken()")
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
	_logger.LogDebug(">>> Entering Button2_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting Button2_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Label3_Click(sender As Object, e As EventArgs) Handles Label3.Click
	_logger.LogDebug(">>> Entering Label3_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting Label3_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
	_logger.LogDebug(">>> Entering TextBox1_TextChanged(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting TextBox1_TextChanged(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Label6_Click(sender As Object, e As EventArgs) Handles Label6.Click
	_logger.LogDebug(">>> Entering Label6_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting Label6_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub PanelCredentials_Paint(sender As Object, e As PaintEventArgs) Handles PanelCredentials.Paint
	_logger.LogDebug(">>> Entering PanelCredentials_Paint(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting PanelCredentials_Paint(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub txtPath_TextChanged(sender As Object, e As EventArgs) Handles txtPath.TextChanged
	_logger.LogDebug(">>> Entering txtPath_TextChanged(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting txtPath_TextChanged(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Label2_Click(sender As Object, e As EventArgs) Handles Label2.Click
	_logger.LogDebug(">>> Entering Label2_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting Label2_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Label1_Click(sender As Object, e As EventArgs) Handles Label1.Click
	_logger.LogDebug(">>> Entering Label1_Click(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting Label1_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TxtQuery_TextChanged(sender As Object, e As EventArgs) Handles TxtQuery.TextChanged
	_logger.LogDebug(">>> Entering TxtQuery_TextChanged(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting TxtQuery_TextChanged(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub txt_result_TextChanged(sender As Object, e As EventArgs) Handles txt_result.TextChanged
	_logger.LogDebug(">>> Entering txt_result_TextChanged(sender={Sender},e={E})", sender, e)

	_logger.LogDebug("<<< Exiting txt_result_TextChanged(sender={Sender},e={E})", sender, e)
    End Sub
End Class