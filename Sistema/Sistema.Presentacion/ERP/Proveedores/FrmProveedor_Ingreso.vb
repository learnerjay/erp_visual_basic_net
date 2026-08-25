Imports Microsoft.Extensions.Logging
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
﻿Public Class FrmProveedor_Ingreso
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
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
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NPersona
            DgvListado.DataSource = Neg.ListarProveedores()
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Listar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Listar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Listar()")
    End Sub

    Private Sub Buscar()
		_logger.LogDebug(">>> Entering Buscar()")
        Try
            Dim Neg As New Negocio.NPersona
            Dim Valor As String
            Valor = TxtValor.Text
			_logger.LogDebug("Buscar(): Valor → {Valor}", Valor)
            DgvListado.DataSource = Neg.BuscarProveedores(Valor)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Buscar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Buscar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Buscar()")
    End Sub
    Private Sub FrmProveedor_Ingreso_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmProveedor_Ingreso_Load(sender={Sender},e={E})", sender, e)
        Me.Listar()
		_logger.LogDebug("<<< Exiting FrmProveedor_Ingreso_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		_logger.LogDebug(">>> Entering BtnBuscar_Click(sender={Sender},e={E})", sender, e)
        Me.Buscar()
		_logger.LogDebug("<<< Exiting BtnBuscar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		_logger.LogDebug(">>> Entering DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
        Variables.IdProveedor = DgvListado.SelectedCells.Item(1).Value
        Variables.NombreProveedor = DgvListado.SelectedCells.Item(3).Value
        Me.Close()
		_logger.LogDebug("<<< Exiting DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
    End Sub
End Class