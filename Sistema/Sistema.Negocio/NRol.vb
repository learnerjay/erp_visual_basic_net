Imports Microsoft.Extensions.Logging
﻿Imports Sistema.Datos
Public Class NRol
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Public Function Listar() As DataTable
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Datos As New DRol
            Dim Tabla As New DataTable
            Tabla = Datos.Listar()
			_logger.LogDebug("Listar(): Tabla → {Tabla}", Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in Listar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting Listar()")
    End Function
End Class
