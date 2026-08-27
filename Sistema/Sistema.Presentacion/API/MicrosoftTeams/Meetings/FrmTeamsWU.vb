Imports Sistema.Entidades
Imports Sistema.Negocio

Public Class FrmTeamsWU
    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnConnect_Click(sender={0},e={1})", sender, e))
        GetTokenWU()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnConnect_Click(sender={0},e={1})", sender, e))
    End Sub

    Public Sub GetTokenWU()
		System.Diagnostics.Trace.WriteLine(">>> Entering GetTokenWU()")
        Dim cred As New AuthDto
        cred.UsuarioEmail = TxtUser.Text
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): cred.UsuarioEmail → {0}", cred.UsuarioEmail))
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): cred.Password → {0}", cred.Password))
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): cred.Client_secret → {0}", cred.Client_secret))
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): cred.TeamsClientId → {0}", cred.TeamsClientId))
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): v → {0}", v))
        cred.Password = TxtPassword.Text
        cred.Client_secret = txtSecret.Text
        cred.TeamsClientId = txtClientID.Text
        Dim v As String = OauthHelper.GetTeamsAuthorization(cred)
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("GetTokenWU(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetTokenWU()")
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Button1_Click(sender={0},e={1})", sender, e))
        GetToken()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Button1_Click(sender={0},e={1})", sender, e))
    End Sub

    Public Sub GetToken()
		System.Diagnostics.Trace.WriteLine(">>> Entering GetToken()")
        Dim cred As New AuthDto
        cred.Client_secret = txtSecret.Text.Trim()
        cred.TeamsClientId = txtClientID.Text.Trim()
        Dim v As String = OauthHelper.GetTeamsAuthorizationWOAsync(cred)
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): v → {0}", v))
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("GetToken(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetToken()")
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Button2_Click(sender={0},e={1})", sender, e))
        ClearFields()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Button2_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ClearFields()
		System.Diagnostics.Trace.WriteLine(">>> Entering ClearFields()")
		System.Diagnostics.Trace.WriteLine(String.Format("ClearFields(): txtPath.Text → {0}", txtPath.Text))
        txtPath.Text = String.Empty
        'TxtUser.Text = String.Empty
        'TxtPassword.Text = String.Empty
        txt_result.Text = String.Empty
		System.Diagnostics.Trace.WriteLine(String.Format("ClearFields(): txt_result.Text → {0}", txt_result.Text))
		System.Diagnostics.Trace.WriteLine("<<< Exiting ClearFields()")
    End Sub
End Class