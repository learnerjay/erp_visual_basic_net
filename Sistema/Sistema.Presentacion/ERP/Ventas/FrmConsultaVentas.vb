Imports Microsoft.Extensions.Logging
﻿'Option Strict On
Option Explicit On
Public Class FrmConsultaVentas
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private DtDetalle As New DataTable
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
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
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub

    Private Sub Filtrar()
		_logger.LogDebug(">>> Entering Filtrar()")
        Try
            Dim Neg As New Negocio.NVenta
            Dim FechaInicio As Date, FechaFin As Date
            FechaInicio = DtFechaInicio.Value
			_logger.LogDebug("Filtrar(): FechaInicio → {FechaInicio}", FechaInicio)
			_logger.LogDebug("Filtrar(): FechaFin → {FechaFin}", FechaFin)
            FechaFin = DtFechaFin.Value
            DgvListado.DataSource = Neg.ConsultaFechas(FechaInicio, FechaFin)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Filtrar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Filtrar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Filtrar()")
    End Sub
    Private Sub FrmConsultaVentas_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmConsultaVentas_Load(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("FrmConsultaVentas_Load(sender={Sender},e={E}): PanelMostrar.Visible → {Arg2}", sender, e, PanelMostrar.Visible)
        PanelMostrar.Visible = False
		_logger.LogDebug("<<< Exiting FrmConsultaVentas_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnFiltrar_Click(sender As Object, e As EventArgs) Handles BtnFiltrar.Click
		_logger.LogDebug(">>> Entering BtnFiltrar_Click(sender={Sender},e={E})", sender, e)
        Me.Filtrar()
		_logger.LogDebug("<<< Exiting BtnFiltrar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnVerComprobante_Click(sender As Object, e As EventArgs) Handles BtnVerComprobante.Click
		_logger.LogDebug(">>> Entering BtnVerComprobante_Click(sender={Sender},e={E})", sender, e)
        Try
            Variables.IdVenta = DgvListado.SelectedCells.Item(1).Value
            'FrmReporteComprobanteVenta.ShowDialog()
        Catch ex As Exception
			_logger.LogError("Exception in BtnVerComprobante_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting BtnVerComprobante_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		_logger.LogDebug(">>> Entering DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
        Try
            Dim Neg As New Negocio.NVenta
            DgvMostrarDetalle.DataSource = Neg.ListarDetalle(DgvListado.SelectedCells.Item(1).Value)

            Dim Total As Decimal = 0
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): Total → {Total}", sender, e, Total)
            Dim SubTotal As Decimal = 0
            Dim TotalImpuesto As Decimal = 0

            Total = DgvListado.SelectedCells.Item(10).Value
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): SubTotal → {SubTotal}", sender, e, SubTotal)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): TotalImpuesto → {TotalImpuesto}", sender, e, TotalImpuesto)
            SubTotal = Math.Round(Total / (1 + DgvListado.SelectedCells.Item(9).Value), 2)
            TotalImpuesto = Total - SubTotal

            LblTotalM.Text = Total
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblTotalM.Text → {Arg2}", sender, e, LblTotalM.Text)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblTotalImpuestoM.Text → {Arg2}", sender, e, LblTotalImpuestoM.Text)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblSubTotalM.Text → {Arg2}", sender, e, LblSubTotalM.Text)
            LblTotalImpuestoM.Text = TotalImpuesto
            LblSubTotalM.Text = SubTotal

            PanelMostrar.Visible = True
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): PanelMostrar.Visible → {Arg2}", sender, e, PanelMostrar.Visible)
        Catch ex As Exception
			_logger.LogError("Exception in DgvListado_CellDoubleClick(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCerrarM_Click(sender As Object, e As EventArgs) Handles BtnCerrarM.Click
		_logger.LogDebug(">>> Entering BtnCerrarM_Click(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("BtnCerrarM_Click(sender={Sender},e={E}): PanelMostrar.Visible → {Arg2}", sender, e, PanelMostrar.Visible)
        PanelMostrar.Visible = False
		_logger.LogDebug("<<< Exiting BtnCerrarM_Click(sender={Sender},e={E})", sender, e)
    End Sub
End Class