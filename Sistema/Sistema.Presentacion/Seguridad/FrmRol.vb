Imports Microsoft.Extensions.Logging
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
﻿Public Class FrmRol
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 150
        DgvListado.Columns(0).HeaderText = "ID"
        DgvListado.Columns(1).HeaderText = "Nombre"
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NRol
            DgvListado.DataSource = Neg.Listar()
            LblTotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Listar(): LblTotal.Text → {Arg0}", LblTotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Listar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Listar()")
    End Sub
    Private Sub FrmRol_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmRol_Load(sender={Sender},e={E})", sender, e)
        Me.Listar()
		_logger.LogDebug("<<< Exiting FrmRol_Load(sender={Sender},e={E})", sender, e)
    End Sub
End Class