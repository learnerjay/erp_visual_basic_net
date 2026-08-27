Option Strict On
Option Explicit On
Imports Sistema.Entidades
Imports System.Data.SqlClient
Public Class DCategoria
    Inherits Conexion

    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("categoria_listar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Comando.CommandType → {0}", Comando.CommandType))
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            MyBase.conn.Open()
            Resultado = Comando.ExecuteReader()
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Resultado → {0}", Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("Listar(): query {0} took {1} ms", "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Function

    Public Function Buscar(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Buscar(Valor={0})", Valor))
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("categoria_buscar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(Valor={0}): Comando.CommandType → {1}", Valor, Comando.CommandType))
            Comando.Parameters.Add("@valor", SqlDbType.VarChar).Value = Valor
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(Valor={0}): Resultado → {1}", Valor, Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("Buscar(Valor={0}): query {1} took {2} ms", Valor, "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Resultado = Comando.ExecuteReader()
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Buscar(Valor={0}): {1}", Valor, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Buscar(Valor={0})", Valor))
    End Function

    Public Function Seleccionar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Seleccionar()")
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("categoria_seleccionar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Seleccionar(): Comando.CommandType → {0}", Comando.CommandType))
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            MyBase.conn.Open()
            Resultado = Comando.ExecuteReader()
			System.Diagnostics.Trace.WriteLine(String.Format("Seleccionar(): Resultado → {0}", Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("Seleccionar(): query {0} took {1} ms", "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Seleccionar(): {0}", ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Seleccionar()")
    End Function

    Public Sub Insertar(Obj As Categoria)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0})", Obj))
        Try
            Dim Comando As New SqlCommand("categoria_insertar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Insertar(Obj={0}): Comando.CommandType → {1}", Obj, Comando.CommandType))
            Comando.Parameters.Add("@nombre", SqlDbType.VarChar).Value = Obj.Nombre
            Comando.Parameters.Add("@descripcion", SqlDbType.VarChar).Value = Obj.Descripcion
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Insertar(Obj={0}): query {1} took {2} ms", Obj, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0}): {1}", Obj, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0})", Obj))
    End Sub

    Public Sub Actualizar(Obj As Categoria)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Actualizar(Obj={0})", Obj))
        Try
            Dim Comando As New SqlCommand("categoria_actualizar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Actualizar(Obj={0}): Comando.CommandType → {1}", Obj, Comando.CommandType))
            Comando.Parameters.Add("@idcategoria", SqlDbType.Int).Value = Obj.IdCategoria
            Comando.Parameters.Add("@nombre", SqlDbType.VarChar).Value = Obj.Nombre
            Comando.Parameters.Add("@descripcion", SqlDbType.VarChar).Value = Obj.Descripcion
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Actualizar(Obj={0}): query {1} took {2} ms", Obj, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Actualizar(Obj={0}): {1}", Obj, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Actualizar(Obj={0})", Obj))
    End Sub

    Public Sub Eliminar(Id As Integer)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Eliminar(Id={0})", Id))
        Try
            Dim Comando As New SqlCommand("categoria_eliminar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Eliminar(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idcategoria", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Eliminar(Id={0}): query {1} took {2} ms", Id, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Eliminar(Id={0}): {1}", Id, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Eliminar(Id={0})", Id))
    End Sub

    Public Sub Desactivar(Id As Integer)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Desactivar(Id={0})", Id))
        Try
            Dim Comando As New SqlCommand("categoria_desactivar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Desactivar(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idcategoria", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Desactivar(Id={0}): query {1} took {2} ms", Id, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Desactivar(Id={0}): {1}", Id, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Desactivar(Id={0})", Id))
    End Sub

    Public Sub Activar(Id As Integer)
        Try
            Dim Comando As New SqlCommand("categoria_activar", MyBase.conn) With {
                .CommandType = CommandType.StoredProcedure
            }
            Comando.Parameters.Add("@idcategoria", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
