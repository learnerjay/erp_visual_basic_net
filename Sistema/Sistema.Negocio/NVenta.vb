Imports Sistema.Entidades
Imports Sistema.Datos
Imports Microsoft.Extensions.Logging
Public Class NVenta
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Public Function Listar() As DataTable
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Datos As New DVenta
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

    Public Function Buscar(Valor As String) As DataTable
		_logger.LogDebug(">>> Entering Buscar(Valor={Valor})", Valor)
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.Buscar(Valor)
			_logger.LogDebug("Buscar(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in Buscar(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting Buscar(Valor={Valor})", Valor)
    End Function

    Public Function ConsultaFechas(FechaInicio As Date, FechaFin As Date) As DataTable
		_logger.LogDebug(">>> Entering ConsultaFechas(FechaInicio={FechaInicio},FechaFin={FechaFin})", FechaInicio, FechaFin)
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.ConsultaFechas(FechaInicio, FechaFin)
			_logger.LogDebug("ConsultaFechas(FechaInicio={FechaInicio},FechaFin={FechaFin}): Tabla → {Tabla}", FechaInicio, FechaFin, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in ConsultaFechas(FechaInicio={FechaInicio},FechaFin={FechaFin}): {Arg2}", FechaInicio, FechaFin, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting ConsultaFechas(FechaInicio={FechaInicio},FechaFin={FechaFin})", FechaInicio, FechaFin)
    End Function

    Public Function ListarDetalle(Id As Integer) As DataTable
		_logger.LogDebug(">>> Entering ListarDetalle(Id={Id})", Id)
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.ListarDetalle(Id)
			_logger.LogDebug("ListarDetalle(Id={Id}): Tabla → {Tabla}", Id, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in ListarDetalle(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting ListarDetalle(Id={Id})", Id)
    End Function

    Public Function Anular(Id As Integer) As Boolean
		_logger.LogDebug(">>> Entering Anular(Id={Id})", Id)
        Try
            Dim Datos As New DVenta
            Datos.Anular(Id)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Anular(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Anular(Id={Id})", Id)
    End Function

    Public Function Insertar(Obj As Venta, Det As DataTable) As Boolean
		_logger.LogDebug(">>> Entering Insertar(Obj={Obj},Det={Det})", Obj, Det)
        Try
            Dim Datos As New DVenta
            Datos.Insertar(Obj, Det)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Insertar(Obj={Obj},Det={Det}): {Arg2}", Obj, Det, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Insertar(Obj={Obj},Det={Det})", Obj, Det)
    End Function
End Class
