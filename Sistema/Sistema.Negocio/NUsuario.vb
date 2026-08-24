Imports Sistema.Datos
Imports Sistema.Entidades
Imports Microsoft.Extensions.Logging
Public Class NUsuario
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Public Function Listar() As DataTable
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Datos As New DUsuario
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
            Dim Datos As New DUsuario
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

    Public Function Login(Email As String, Clave As String) As Usuario
		_logger.LogDebug(">>> Entering Login(Email={Email},Clave={Clave})", Email, Clave)
        Try
            Dim Usu As New Usuario
            Dim Datos As New DUsuario
            Dim Tabla As New DataTable
            Tabla = Datos.Login(Email, Clave)
			_logger.LogDebug("Login(Email={Email},Clave={Clave}): Tabla → {Tabla}", Email, Clave, Tabla)
            If (Tabla.Rows.Count > 0) Then
                Usu.IdUsuario = Tabla.Rows(0).Item(0).ToString
                Usu.IdRol = Tabla.Rows(0).Item(1).ToString
                Usu.Rol = Tabla.Rows(0).Item(2).ToString
                Usu.Nombre = Tabla.Rows(0).Item(3).ToString
                Usu.Estado = Tabla.Rows(0).Item(4).ToString
                Return Usu
            Else
                Return Nothing
            End If
        Catch ex As Exception
			_logger.LogError("Exception in Login(Email={Email},Clave={Clave}): {Arg2}", Email, Clave, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting Login(Email={Email},Clave={Clave})", Email, Clave)
    End Function

    Public Function Insertar(Obj As Usuario) As Boolean
		_logger.LogDebug(">>> Entering Insertar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DUsuario
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Insertar(Obj={Obj}): {Arg1}", Obj, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Insertar(Obj={Obj})", Obj)
    End Function

    Public Function Actualizar(Obj As Usuario) As Boolean
		_logger.LogDebug(">>> Entering Actualizar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DUsuario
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
            Dim Datos As New DUsuario
            Datos.Eliminar(Id)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Eliminar(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Eliminar(Id={Id})", Id)
    End Function

    Public Function Desactivar(Id As Integer) As Boolean
		_logger.LogDebug(">>> Entering Desactivar(Id={Id})", Id)
        Try
            Dim Datos As New DUsuario
            Datos.Desactivar(Id)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Desactivar(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Desactivar(Id={Id})", Id)
    End Function

    Public Function Activar(Id As Integer) As Boolean
		_logger.LogDebug(">>> Entering Activar(Id={Id})", Id)
        Try
            Dim Datos As New DUsuario
            Datos.Activar(Id)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Activar(Id={Id}): {Arg1}", Id, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Activar(Id={Id})", Id)
    End Function
End Class
