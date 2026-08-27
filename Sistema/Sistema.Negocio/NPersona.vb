Imports Sistema.Entidades
Imports Sistema.Datos
Public Class NPersona
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Datos As New DPersona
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
    Public Function ListarProveedores() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering ListarProveedores()")
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.ListarProveedores()
			System.Diagnostics.Trace.WriteLine(String.Format("ListarProveedores(): Tabla → {0}", Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ListarProveedores(): {0}", ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting ListarProveedores()")
    End Function
    Public Function ListarClientes() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering ListarClientes()")
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.ListarClientes()
			System.Diagnostics.Trace.WriteLine(String.Format("ListarClientes(): Tabla → {0}", Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ListarClientes(): {0}", ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting ListarClientes()")
    End Function

    Public Function Buscar(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Buscar(Valor={0})", Valor))
        Try
            Dim Datos As New DPersona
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
    Public Function BuscarProveedores(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BuscarProveedores(Valor={0})", Valor))
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarProveedores(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("BuscarProveedores(Valor={0}): Tabla → {1}", Valor, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BuscarProveedores(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BuscarProveedores(Valor={0})", Valor))
    End Function
    Public Function BuscarClientes(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BuscarClientes(Valor={0})", Valor))
        Try
            Dim Datos As New DPersona
            Dim Tabla As New DataTable
            Tabla = Datos.BuscarClientes(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("BuscarClientes(Valor={0}): Tabla → {1}", Valor, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BuscarClientes(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BuscarClientes(Valor={0})", Valor))
    End Function

    Public Function Insertar(Obj As Persona) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0})", Obj))
        Try
            Dim Datos As New DPersona
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0}): {1}", Obj, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0})", Obj))
    End Function

    Public Function Actualizar(Obj As Persona) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Actualizar(Obj={0})", Obj))
        Try
            Dim Datos As New DPersona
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
            Dim Datos As New DPersona
            Datos.Eliminar(Id)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Eliminar(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Eliminar(Id={0})", Id))
    End Function
End Class
