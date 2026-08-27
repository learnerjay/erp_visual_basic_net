Imports Google.Apis.Calendar.v3
Imports Google.Apis.Calendar.v3.Data
Imports Sistema.Negocio

Public Class FrmCalendarGoogle2
    Private Sub btnConnect_Click(sender As Object, e As EventArgs) Handles btnConnect.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnConnect_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("btnConnect_Click(sender={0},e={1}): v → {2}", sender, e, v))
        Dim v As String = OauthHelper.GetGoogleAuthorizationFile()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("btnConnect_Click(sender={0},e={1}): txt_result.Text → {2}", sender, e, txt_result.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnConnect_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub btnRestApiGoogleAuth_Click(sender As Object, e As EventArgs) Handles btnRestApiGoogleAuth.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnRestApiGoogleAuth_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("btnRestApiGoogleAuth_Click(sender={0},e={1}): v → {2}", sender, e, v))
        Dim v As String = OauthHelper.GetGoogleAuthorization()
        Dim oauth_token As String = v
        txt_result.Text = oauth_token
		System.Diagnostics.Trace.WriteLine(String.Format("btnRestApiGoogleAuth_Click(sender={0},e={1}): txt_result.Text → {2}", sender, e, txt_result.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnRestApiGoogleAuth_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub CreateGoogleMeeting()
        Dim creator = New GoogleMeetingCreator("C://credenciales2.json")
        Dim summary = "Título de la reunión"
        Dim description = "Descripción de la reunión"
        Dim startTime = DateTime.Now.AddHours(1) ' Hora de inicio de la reunión (1 hora en el futuro)
        Dim endTime = startTime.AddHours(2) ' Hora de finalización de la reunión (2 horas después de la hora de inicio)

        Dim attendees = New List(Of EventAttendee)() From {
        New EventAttendee() With {.Email = "dev@bw2workspace.com"}
        }

        Dim meetingId = creator.CreateMeeting(summary, description, startTime, endTime, attendees)
        txt_result.Text = "La reunión ha sido creada exitosamente. ID de la reunión: " & meetingId
        'Console.WriteLine("La reunión ha sido creada exitosamente. ID de la reunión: " & meetingId)
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Button1_Click(sender={0},e={1})", sender, e))
        CreateGoogleMeeting()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Button1_Click(sender={0},e={1})", sender, e))
    End Sub
End Class