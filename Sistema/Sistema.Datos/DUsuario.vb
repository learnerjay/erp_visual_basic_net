Option Strict On
Option Explicit On
Imports Sistema.Entidades
Imports System.Data.SqlClient
Public Class DUsuario
    Inherits Conexion

    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("usuario_listar", MyBase.conn)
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
            Dim Comando As New SqlCommand("usuario_buscar", MyBase.conn)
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

    Public Function Login(Email As String, Clave As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Login(Email={0},Clave={1})", Email, Clave))
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("usuario_login", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Login(Email={0},Clave={1}): Comando.CommandType → {2}", Email, Clave, Comando.CommandType))
            Comando.Parameters.Add("@email", SqlDbType.VarChar).Value = Email
            Comando.Parameters.Add("@clave", SqlDbType.VarChar).Value = Clave
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Login(Email={0},Clave={1}): Resultado → {2}", Email, Clave, Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("Login(Email={0},Clave={1}): query {2} took {3} ms", Email, Clave, "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Resultado = Comando.ExecuteReader()
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Login(Email={0},Clave={1}): {2}", Email, Clave, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Login(Email={0},Clave={1})", Email, Clave))
    End Function

    Public Sub Insertar(Obj As Usuario)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0})", Obj))
        Try
            Dim Comando As New SqlCommand("usuario_insertar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Insertar(Obj={0}): Comando.CommandType → {1}", Obj, Comando.CommandType))
            Comando.Parameters.Add("@idrol", SqlDbType.Int).Value = Obj.IdRol
            Comando.Parameters.Add("@nombre", SqlDbType.VarChar).Value = Obj.Nombre
            Comando.Parameters.Add("@tipo_documento", SqlDbType.VarChar).Value = Obj.TipoDocumento
            Comando.Parameters.Add("@num_documento", SqlDbType.VarChar).Value = Obj.NumDocumento
            Comando.Parameters.Add("@direccion", SqlDbType.VarChar).Value = Obj.Direccion
            Comando.Parameters.Add("@telefono", SqlDbType.VarChar).Value = Obj.Telefono
            Comando.Parameters.Add("@email", SqlDbType.VarChar).Value = Obj.Email
            Comando.Parameters.Add("@clave", SqlDbType.VarChar).Value = Obj.Clave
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

    Public Sub Actualizar(Obj As Usuario)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Actualizar(Obj={0})", Obj))
        Try
            Dim Comando As New SqlCommand("usuario_actualizar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Actualizar(Obj={0}): Comando.CommandType → {1}", Obj, Comando.CommandType))
            Comando.Parameters.Add("@idusuario", SqlDbType.Int).Value = Obj.IdUsuario
            Comando.Parameters.Add("@idrol", SqlDbType.Int).Value = Obj.IdRol
            Comando.Parameters.Add("@nombre", SqlDbType.VarChar).Value = Obj.Nombre
            Comando.Parameters.Add("@tipo_documento", SqlDbType.VarChar).Value = Obj.TipoDocumento
            Comando.Parameters.Add("@num_documento", SqlDbType.VarChar).Value = Obj.NumDocumento
            Comando.Parameters.Add("@direccion", SqlDbType.VarChar).Value = Obj.Direccion
            Comando.Parameters.Add("@telefono", SqlDbType.VarChar).Value = Obj.Telefono
            Comando.Parameters.Add("@email", SqlDbType.VarChar).Value = Obj.Email
            Comando.Parameters.Add("@clave", SqlDbType.VarChar).Value = Obj.Clave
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
            Dim Comando As New SqlCommand("usuario_eliminar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Eliminar(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idusuario", SqlDbType.Int).Value = Id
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
            Dim Comando As New SqlCommand("usuario_desactivar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Desactivar(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idusuario", SqlDbType.Int).Value = Id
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
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Activar(Id={0})", Id))
        Try
            Dim Comando As New SqlCommand("usuario_activar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Activar(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idusuario", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Activar(Id={0}): query {1} took {2} ms", Id, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Activar(Id={0}): {1}", Id, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Activar(Id={0})", Id))
    End Sub
End Class
