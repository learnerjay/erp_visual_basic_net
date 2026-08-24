Imports Sistema.Datos
Imports Sistema.Entidades
Imports Microsoft.Extensions.Logging
Public Class NArticulo
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Public Function Listar() As DataTable
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Datos As New DArticulo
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
            Dim Datos As New DArticulo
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

    Public Function BuscarVenta(Valor As String) As DataTable
		_logger.LogDebug(">>> Entering BuscarVenta(Valor={Valor})", Valor)
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarVenta(Valor)
			_logger.LogDebug("BuscarVenta(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            Return Tabla
        Catch ex As Exception
			_logger.LogError("Exception in BuscarVenta(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting BuscarVenta(Valor={Valor})", Valor)
    End Function

    Public Function BuscarCodigo(Valor As String) As Articulo
		_logger.LogDebug(">>> Entering BuscarCodigo(Valor={Valor})", Valor)
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Dim Art As New Articulo
            Tabla = Datos.BuscarCodigo(Valor)
			_logger.LogDebug("BuscarCodigo(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            If (Tabla.Rows.Count > 0) Then
                Art.IdArticulo = Tabla.Rows(0).Item(0).ToString
                Art.Codigo = Tabla.Rows(0).Item(1).ToString
                Art.Nombre = Tabla.Rows(0).Item(2).ToString
                Art.PrecioVenta = Tabla.Rows(0).Item(3).ToString
                Art.Stock = Tabla.Rows(0).Item(4).ToString
                Return Art
            Else
                Return Nothing
            End If
        Catch ex As Exception
			_logger.LogError("Exception in BuscarCodigo(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting BuscarCodigo(Valor={Valor})", Valor)
    End Function

    Public Function BuscarCodigoVenta(Valor As String) As Articulo
		_logger.LogDebug(">>> Entering BuscarCodigoVenta(Valor={Valor})", Valor)
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Dim Art As New Articulo
            Tabla = Datos.BuscarCodigoVenta(Valor)
			_logger.LogDebug("BuscarCodigoVenta(Valor={Valor}): Tabla → {Tabla}", Valor, Tabla)
            If (Tabla.Rows.Count > 0) Then
                Art.IdArticulo = Tabla.Rows(0).Item(0).ToString
                Art.Codigo = Tabla.Rows(0).Item(1).ToString
                Art.Nombre = Tabla.Rows(0).Item(2).ToString
                Art.PrecioVenta = Tabla.Rows(0).Item(3).ToString
                Art.Stock = Tabla.Rows(0).Item(4).ToString
                Return Art
            Else
                Return Nothing
            End If
        Catch ex As Exception
			_logger.LogError("Exception in BuscarCodigoVenta(Valor={Valor}): {Arg1}", Valor, ex.getMessage())
            MsgBox(ex.Message)
            Return Nothing
        End Try
		_logger.LogDebug("<<< Exiting BuscarCodigoVenta(Valor={Valor})", Valor)
    End Function

    Public Function Insertar(Obj As Articulo) As Boolean
		_logger.LogDebug(">>> Entering Insertar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DArticulo
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			_logger.LogError("Exception in Insertar(Obj={Obj}): {Arg1}", Obj, ex.getMessage())
            MsgBox(ex.Message)
            Return False
        End Try
		_logger.LogDebug("<<< Exiting Insertar(Obj={Obj})", Obj)
    End Function

    Public Function Actualizar(Obj As Articulo) As Boolean
		_logger.LogDebug(">>> Entering Actualizar(Obj={Obj})", Obj)
        Try
            Dim Datos As New DArticulo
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
            Dim Datos As New DArticulo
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
            Dim Datos As New DArticulo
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
            Dim Datos As New DArticulo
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
