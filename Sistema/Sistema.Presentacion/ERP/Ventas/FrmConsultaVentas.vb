Imports Microsoft.Extensions.Logging
'Option Strict On
Option Explicit On
Public Class FrmConsultaVentas
    Private DtDetalle As New DataTable
    Private Sub Formato()
		System.Diagnostics.Trace.WriteLine(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(2).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 60
        DgvListado.Columns(3).Width = 150
        DgvListado.Columns(4).Width = 150
        DgvListado.Columns(5).Width = 100
        DgvListado.Columns(6).Width = 70
        DgvListado.Columns(7).Width = 70
        DgvListado.Columns(8).Width = 60
        DgvListado.Columns(9).Width = 100
        DgvListado.Columns(10).Width = 100
        DgvListado.Columns(11).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
		System.Diagnostics.Trace.WriteLine("<<< Exiting Formato()")
    End Sub

    Private Sub Filtrar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Filtrar()")
        Try
            Dim Neg As New Negocio.NVenta
            Dim FechaInicio As Date, FechaFin As Date
            FechaInicio = DtFechaInicio.Value
			System.Diagnostics.Trace.WriteLine(String.Format("Filtrar(): FechaInicio → {0}", FechaInicio))
			System.Diagnostics.Trace.WriteLine(String.Format("Filtrar(): FechaFin → {0}", FechaFin))
            FechaFin = DtFechaFin.Value
            DgvListado.DataSource = Neg.ConsultaFechas(FechaInicio, FechaFin)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Filtrar(): Lbltotal.Text → {0}", Lbltotal.Text))
            Me.Formato()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Filtrar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Filtrar()")
    End Sub
    Private Sub FrmConsultaVentas_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmConsultaVentas_Load(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("FrmConsultaVentas_Load(sender={0},e={1}): PanelMostrar.Visible → {2}", sender, e, PanelMostrar.Visible))
        PanelMostrar.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmConsultaVentas_Load(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnFiltrar_Click(sender As Object, e As EventArgs) Handles BtnFiltrar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnFiltrar_Click(sender={0},e={1})", sender, e))
        Me.Filtrar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnFiltrar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnVerComprobante_Click(sender As Object, e As EventArgs) Handles BtnVerComprobante.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnVerComprobante_Click(sender={0},e={1})", sender, e))
        Try
            Variables.IdVenta = DgvListado.SelectedCells.Item(1).Value
            'FrmReporteComprobanteVenta.ShowDialog()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnVerComprobante_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnVerComprobante_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
        Try
            Dim Neg As New Negocio.NVenta
            DgvMostrarDetalle.DataSource = Neg.ListarDetalle(DgvListado.SelectedCells.Item(1).Value)

            Dim Total As Decimal = 0
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): Total → {2}", sender, e, Total))
            Dim SubTotal As Decimal = 0
            Dim TotalImpuesto As Decimal = 0

            Total = DgvListado.SelectedCells.Item(10).Value
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): SubTotal → {2}", sender, e, SubTotal))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): TotalImpuesto → {2}", sender, e, TotalImpuesto))
            SubTotal = Math.Round(Total / (1 + DgvListado.SelectedCells.Item(9).Value), 2)
            TotalImpuesto = Total - SubTotal

            LblTotalM.Text = Total
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblTotalM.Text → {2}", sender, e, LblTotalM.Text))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblTotalImpuestoM.Text → {2}", sender, e, LblTotalImpuestoM.Text))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblSubTotalM.Text → {2}", sender, e, LblSubTotalM.Text))
            LblTotalImpuestoM.Text = TotalImpuesto
            LblSubTotalM.Text = SubTotal

            PanelMostrar.Visible = True
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): PanelMostrar.Visible → {2}", sender, e, PanelMostrar.Visible))
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in DgvListado_CellDoubleClick(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnCerrarM_Click(sender As Object, e As EventArgs) Handles BtnCerrarM.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCerrarM_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("BtnCerrarM_Click(sender={0},e={1}): PanelMostrar.Visible → {2}", sender, e, PanelMostrar.Visible))
        PanelMostrar.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCerrarM_Click(sender={0},e={1})", sender, e))
    End Sub
End Class