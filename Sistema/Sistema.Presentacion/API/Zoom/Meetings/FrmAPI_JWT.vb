Imports Microsoft.Extensions.Logging
Imports Sistema.Negocio

Public Class FrmGoogleCalendar

    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnConnect_Click(sender={0},e={1})", sender, e))
        GetToken()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnConnect_Click(sender={0},e={1})", sender, e))
    End Sub


    Public Sub GetToken()
		System.Diagnostics.Trace.WriteLine(">>> Entering GetToken()")
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): v → {0}", v))
        Dim v As String = JWTHelper.GetZoomAuthorization()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetToken()")
    End Sub

End Class