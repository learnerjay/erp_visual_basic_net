Option Strict On
Option Explicit On
Imports Sistema.Datos
Imports Sistema.Entidades
Public Class NCategoria
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Datos As New DCategoria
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
            Dim Datos As New DCategoria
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

    Public Function Seleccionar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Seleccionar()")
        Try
            Dim Datos As New DCategoria
            Dim Tabla As New DataTable
            Tabla = Datos.Seleccionar()
			System.Diagnostics.Trace.WriteLine(String.Format("Seleccionar(): Tabla → {0}", Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Seleccionar(): {0}", ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Seleccionar()")
    End Function

    Public Function Insertar(Obj As Categoria) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0})", Obj))
        Try
            Dim Datos As New DCategoria
            Datos.Insertar(Obj)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0}): {1}", Obj, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0})", Obj))
    End Function

    Public Function Actualizar(Obj As Categoria) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Actualizar(Obj={0})", Obj))
        Try
            Dim Datos As New DCategoria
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
            Dim Datos As New DCategoria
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
            Dim Datos As New DCategoria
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
            Dim Datos As New DCategoria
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
