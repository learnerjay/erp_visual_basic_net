Imports Microsoft.Extensions.Logging
Public Class FrmRol
    Private Sub Formato()
		System.Diagnostics.Trace.WriteLine(">>> Entering Formato()")
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 150
        DgvListado.Columns(0).HeaderText = "ID"
        DgvListado.Columns(1).HeaderText = "Nombre"
		System.Diagnostics.Trace.WriteLine("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NRol
            DgvListado.DataSource = Neg.Listar()
            LblTotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): LblTotal.Text → {0}", LblTotal.Text))
            Me.Formato()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Sub
    Private Sub FrmRol_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmRol_Load(sender={0},e={1})", sender, e))
        Me.Listar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmRol_Load(sender={0},e={1})", sender, e))
    End Sub
End Class