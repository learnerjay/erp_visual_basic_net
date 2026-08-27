Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports Sistema.Entidades
Public Class DVenta
    Inherits Conexion
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("venta_listar", MyBase.conn)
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
            Dim Comando As New SqlCommand("venta_buscar", MyBase.conn)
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

    Public Function ConsultaFechas(FechaInicio As Date, FechaFin As Date) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ConsultaFechas(FechaInicio={0},FechaFin={1})", FechaInicio, FechaFin))
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("venta_consulta_fechas", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("ConsultaFechas(FechaInicio={0},FechaFin={1}): Comando.CommandType → {2}", FechaInicio, FechaFin, Comando.CommandType))
            Comando.Parameters.Add("@fecha_inicio", SqlDbType.Date).Value = FechaInicio
            Comando.Parameters.Add("@fecha_fin", SqlDbType.Date).Value = FechaFin
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("ConsultaFechas(FechaInicio={0},FechaFin={1}): Resultado → {2}", FechaInicio, FechaFin, Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("ConsultaFechas(FechaInicio={0},FechaFin={1}): query {2} took {3} ms", FechaInicio, FechaFin, "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Resultado = Comando.ExecuteReader()
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ConsultaFechas(FechaInicio={0},FechaFin={1}): {2}", FechaInicio, FechaFin, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ConsultaFechas(FechaInicio={0},FechaFin={1})", FechaInicio, FechaFin))
    End Function

    Public Function ListarDetalle(Id As Integer) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ListarDetalle(Id={0})", Id))
        Try
            Dim Resultado As SqlDataReader
            Dim Tabla As New DataTable
            Dim Comando As New SqlCommand("venta_listar_detalle", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("ListarDetalle(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idventa", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("ListarDetalle(Id={0}): Resultado → {1}", Id, Resultado))
            System.Diagnostics.Trace.WriteLine(String.Format("ListarDetalle(Id={0}): query {1} took {2} ms", Id, "Resultado = Comando.ExecuteReader()", __sw.ElapsedMilliseconds))
            Resultado = Comando.ExecuteReader()
            Tabla.Load(Resultado)
            MyBase.conn.Close()
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ListarDetalle(Id={0}): {1}", Id, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ListarDetalle(Id={0})", Id))
    End Function

    Public Sub Anular(Id As Integer)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Anular(Id={0})", Id))
        Try
            Dim Comando As New SqlCommand("venta_anular", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Anular(Id={0}): Comando.CommandType → {1}", Id, Comando.CommandType))
            Comando.Parameters.Add("@idventa", SqlDbType.Int).Value = Id
            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Anular(Id={0}): query {1} took {2} ms", Id, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Anular(Id={0}): {1}", Id, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Anular(Id={0})", Id))
    End Sub

    Public Sub Insertar(Obj As Venta, Det As DataTable)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0},Det={1})", Obj, Det))
        Try
            Dim Comando As New SqlCommand("venta_insertar", MyBase.conn)
            Comando.CommandType = CommandType.StoredProcedure
			System.Diagnostics.Trace.WriteLine(String.Format("Insertar(Obj={0},Det={1}): Comando.CommandType → {2}", Obj, Det, Comando.CommandType))
            Comando.Parameters.Add("@idventa", SqlDbType.Int).Value = Obj.IdVenta
            Comando.Parameters("@idventa").Direction = ParameterDirection.Output
            Comando.Parameters.Add("@idusuario", SqlDbType.Int).Value = Obj.IdUsuario
            Comando.Parameters.Add("@idcliente", SqlDbType.Int).Value = Obj.IdCliente
            Comando.Parameters.Add("@tipo_comprobante", SqlDbType.VarChar).Value = Obj.TipoComprobante
            Comando.Parameters.Add("@serie_comprobante", SqlDbType.VarChar).Value = Obj.SerieComprobante
            Comando.Parameters.Add("@num_comprobante", SqlDbType.VarChar).Value = Obj.NumComprobante
            Comando.Parameters.Add("@impuesto", SqlDbType.Decimal).Value = Obj.Impuesto
            Comando.Parameters.Add("@total", SqlDbType.Decimal).Value = Obj.Total
            Comando.Parameters.Add("@detalle", SqlDbType.Structured).Value = Det

            MyBase.conn.Open()
			Dim __sw As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
			System.Diagnostics.Trace.WriteLine(String.Format("Insertar(Obj={0},Det={1}): query {2} took {3} ms", Obj, Det, "Comando.ExecuteNonQuery()", __sw.ElapsedMilliseconds))
            Comando.ExecuteNonQuery()
            MyBase.conn.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0},Det={1}): {2}", Obj, Det, ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0},Det={1})", Obj, Det))
    End Sub
End Class
