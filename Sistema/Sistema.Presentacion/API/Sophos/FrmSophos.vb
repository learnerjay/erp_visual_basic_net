Imports Microsoft.Extensions.Logging
﻿Imports Sistema.Negocio

Public Class FrmSophos
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance


    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		_logger.LogDebug(">>> Entering btnConnect_Click(sender={Sender},e={E})", sender, e)
        GetSMPTProfiles()
		_logger.LogDebug("<<< Exiting btnConnect_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Public Sub GetSMPTProfiles()
		_logger.LogDebug(">>> Entering GetSMPTProfiles()")
		_logger.LogDebug("GetSMPTProfiles(): v → {V}", v)
        Dim v As String = SophosClientAPI.GetSMPTProfiles()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		_logger.LogDebug("GetSMPTProfiles(): txt_result.Text → {Arg0}", txt_result.Text)
		_logger.LogDebug("<<< Exiting GetSMPTProfiles()")
    End Sub

End Class