Imports Sistema.Datos
Imports Sistema.Entidades
Public Class NArticulo
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Tabla = Datos.Listar()
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Tabla → {0}", Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Function

    Public Function Buscar(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Buscar(Valor={0})", Valor))
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Tabla = Datos.Buscar(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(Valor={0}): Tabla → {1}", Valor, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Buscar(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Buscar(Valor={0})", Valor))
    End Function

    Public Function BuscarVenta(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BuscarVenta(Valor={0})", Valor))
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarVenta(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("BuscarVenta(Valor={0}): Tabla → {1}", Valor, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BuscarVenta(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BuscarVenta(Valor={0})", Valor))
    End Function

    Public Function BuscarCodigo(Valor As String) As Articulo
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BuscarCodigo(Valor={0})", Valor))
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Dim Art As New Articulo
            Tabla = Datos.BuscarCodigo(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("BuscarCodigo(Valor={0}): Tabla → {1}", Valor, Tabla))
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
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BuscarCodigo(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BuscarCodigo(Valor={0})", Valor))
    End Function

    Public Function BuscarCodigoVenta(Valor As String) As Articulo
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BuscarCodigoVenta(Valor={0})", Valor))
        Try
            Dim Datos As New DArticulo
            Dim Tabla As New DataTable
            Dim Art As New Articulo
            Tabla = Datos.BuscarCodigoVenta(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("BuscarCodigoVenta(Valor={0}): Tabla → {1}", Valor, Tabla))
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
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BuscarCodigoVenta(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BuscarCodigoVenta(Valor={0})", Valor))
    End Function

    Public Function Insertar(Obj As Articulo) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0})", Obj))
        Try
            Dim Datos As New DArticulo
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0}): {1}", Obj, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0})", Obj))
    End Function

    Public Function Actualizar(Obj As Articulo) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Actualizar(Obj={0})", Obj))
        Try
            Dim Datos As New DArticulo
            Datos.Actualizar(Obj)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Actualizar(Obj={0}): {1}", Obj, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Actualizar(Obj={0})", Obj))
    End Function

    Public Function Eliminar(Id As Integer) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Eliminar(Id={0})", Id))
        Try
            Dim Datos As New DArticulo
            Datos.Eliminar(Id)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Eliminar(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Eliminar(Id={0})", Id))
    End Function

    Public Function Desactivar(Id As Integer) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Desactivar(Id={0})", Id))
        Try
            Dim Datos As New DArticulo
            Datos.Desactivar(Id)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Desactivar(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Desactivar(Id={0})", Id))
    End Function

    Public Function Activar(Id As Integer) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Activar(Id={0})", Id))
        Try
            Dim Datos As New DArticulo
            Datos.Activar(Id)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Activar(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Activar(Id={0})", Id))
    End Function
End Class
