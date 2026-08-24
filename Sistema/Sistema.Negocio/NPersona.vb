Imports Sistema.Entidades
Imports Sistema.Datos
Imports Microsoft.Extensions.Logging
Public Class NPersona
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Public Function Listar() As DataTable
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Datos As New DPersona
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
    Public Function ListarProveedores() As DataTable
		_logger.LogDebug(">>> Entering ListarProveedores()")
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.ListarProveedores()
			_logger.LogDebug("ListarProveedores(): Tabla → {Tabla}", Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in ListarProveedores(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting ListarProveedores()")
    End Function
    Public Function ListarClientes() As DataTable
		_logger.LogDebug(">>> Entering ListarClientes()")
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.ListarClientes()
			_logger.LogDebug("ListarClientes(): Tabla → {Tabla}", Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in ListarClientes(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting ListarClientes()")
    End Function

    Public Function Buscar(Valor As String) As DataTable
		_logger.LogDebug(">>> Entering Buscar(Valor={Valor})", Valor)
        Try
            Dim Datos As New DPersona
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
    Public Function BuscarProveedores(Valor As String) As DataTable
		_logger.LogDebug(">>> Entering BuscarProveedores(Valor={Valor})", Valor)
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarProveedores(Valor)
			_logger.LogDebug("BuscarProveedores(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in BuscarProveedores(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting BuscarProveedores(Valor={Valor})", Valor)
    End Function
    Public Function BuscarClientes(Valor As String) As DataTable
		_logger.LogDebug(">>> Entering BuscarClientes(Valor={Valor})", Valor)
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarClientes(Valor)
			_logger.LogDebug("BuscarClientes(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in BuscarClientes(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting BuscarClientes(Valor={Valor})", Valor)
    End Function

    Public Function Insertar(Obj As Persona) As Boolean
		_logger.LogDebug(">>> Entering Insertar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DPersona
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Insertar(Obj={Obj}): {Arg1}", Obj, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Insertar(Obj={Obj})", Obj)
    End Function

    Public Function Actualizar(Obj As Persona) As Boolean
		_logger.LogDebug(">>> Entering Actualizar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DPersona
            Datos.Actualizar(Obj)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Actualizar(Obj={Obj}): {Arg1}", Obj, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Actualizar(Obj={Obj})", Obj)
    End Function

    Public Function Eliminar(Id As Integer) As Boolean
		_logger.LogDebug(">>> Entering Eliminar(Id={Id})", Id)
        Try
            Dim Datos As New DPersona
            Datos.Eliminar(Id)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Eliminar(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Eliminar(Id={Id})", Id)
    End Function
End Class
