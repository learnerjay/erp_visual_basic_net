Imports Microsoft.Extensions.Logging
Imports Sistema.Negocio

Public Class FrmAPI_OauthSS
    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnConnect_Click(sender={0},e={1})", sender, e))
        GetToken()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnConnect_Click(sender={0},e={1})", sender, e))
    End Sub


    Public Sub GetToken()
		System.Diagnostics.Trace.WriteLine(">>> Entering GetToken()")
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): v → {0}", v))
        'For async :  Dim v As String = Await OauthHelper.GetTokenOauthServerToServer() 'async method , it forces to make async this method
        'Dim oa As New OauthHelper  'with delegate
        Dim v As String = OauthHelper.GetTokenOauthServerToServer()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetToken()")
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Button2_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Button2_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Label3_Click(sender As Object, e As EventArgs) Handles Label3.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Label3_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Label3_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TextBox1_TextChanged(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TextBox1_TextChanged(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Label6_Click(sender As Object, e As EventArgs) Handles Label6.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Label6_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Label6_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub PanelCredentials_Paint(sender As Object, e As PaintEventArgs) Handles PanelCredentials.Paint
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering PanelCredentials_Paint(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting PanelCredentials_Paint(sender={0},e={1})", sender, e))
    End Sub

    Private Sub txtPath_TextChanged(sender As Object, e As EventArgs) Handles txtPath.TextChanged
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering txtPath_TextChanged(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting txtPath_TextChanged(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Label2_Click(sender As Object, e As EventArgs) Handles Label2.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Label2_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Label2_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Label1_Click(sender As Object, e As EventArgs) Handles Label1.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Label1_Click(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Label1_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TxtQuery_TextChanged(sender As Object, e As EventArgs) Handles TxtQuery.TextChanged
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TxtQuery_TextChanged(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TxtQuery_TextChanged(sender={0},e={1})", sender, e))
    End Sub

    Private Sub txt_result_TextChanged(sender As Object, e As EventArgs) Handles txt_result.TextChanged
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering txt_result_TextChanged(sender={0},e={1})", sender, e))

	System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting txt_result_TextChanged(sender={0},e={1})", sender, e))
    End Sub
End Class