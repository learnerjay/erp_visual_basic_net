Imports Microsoft.Extensions.Logging
Public Class FrmProveedor_Ingreso
    Private Sub Formato()
		System.Diagnostics.Trace.WriteLine(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 80
        DgvListado.Columns(2).Width = 120
        DgvListado.Columns(3).Width = 120
        DgvListado.Columns(4).Width = 100
        DgvListado.Columns(5).Width = 100
        DgvListado.Columns(6).Width = 120
        DgvListado.Columns(7).Width = 100
        DgvListado.Columns(8).Width = 120

        DgvListado.Columns.Item("Seleccionar").Visible = False
		System.Diagnostics.Trace.WriteLine("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NPersona
            DgvListado.DataSource = Neg.ListarProveedores()
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Lbltotal.Text → {0}", Lbltotal.Text))
            Me.Formato()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Sub

    Private Sub Buscar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Buscar()")
        Try
            Dim Neg As New Negocio.NPersona
            Dim Valor As String
            Valor = TxtValor.Text
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(): Valor → {0}", Valor))
            DgvListado.DataSource = Neg.BuscarProveedores(Valor)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(): Lbltotal.Text → {0}", Lbltotal.Text))
            Me.Formato()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Buscar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Buscar()")
    End Sub
    Private Sub FrmProveedor_Ingreso_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmProveedor_Ingreso_Load(sender={0},e={1})", sender, e))
        Me.Listar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmProveedor_Ingreso_Load(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscar_Click(sender={0},e={1})", sender, e))
        Me.Buscar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
        Variables.IdProveedor = DgvListado.SelectedCells.Item(1).Value
        Variables.NombreProveedor = DgvListado.SelectedCells.Item(3).Value
        Me.Close()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
    End Sub
End Class