Imports Microsoft.Extensions.Logging
﻿Imports Sistema.Negocio

Public Class FrmGoogleCalendar
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance

    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		_logger.LogDebug(">>> Entering btnConnect_Click(sender={Sender},e={E})", sender, e)
        GetToken()
		_logger.LogDebug("<<< Exiting btnConnect_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Public Sub GetToken()
		_logger.LogDebug(">>> Entering GetToken()")
		_logger.LogDebug("GetToken(): v → {V}", v)
        Dim v As String = JWTHelper.GetZoomAuthorization()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		_logger.LogDebug("GetToken(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting GetToken()")
    End Sub

End Class