Imports Microsoft.Extensions.Logging
Imports Sistema.Negocio

Public Class FrmSophos


    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnConnect_Click(sender={0},e={1})", sender, e))
        GetSMPTProfiles()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnConnect_Click(sender={0},e={1})", sender, e))
    End Sub


    Public Sub GetSMPTProfiles()
		System.Diagnostics.Trace.WriteLine(">>> Entering GetSMPTProfiles()")
		System.Diagnostics.Trace.WriteLine(String.Format("GetSMPTProfiles(): v → {0}", v))
        Dim v As String = SophosClientAPI.GetSMPTProfiles()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("GetSMPTProfiles(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetSMPTProfiles()")
    End Sub

End Class