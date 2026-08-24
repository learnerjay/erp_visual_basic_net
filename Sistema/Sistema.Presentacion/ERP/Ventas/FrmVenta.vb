Imports Microsoft.Extensions.Logging
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
﻿Public Class FrmVenta
    Private DtDetalle As New DataTable
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(2).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 60
        DgvListado.Columns(3).Width = 150
        DgvListado.Columns(4).Width = 150
        DgvListado.Columns(5).Width = 100
        DgvListado.Columns(6).Width = 70
        DgvListado.Columns(7).Width = 70
        DgvListado.Columns(8).Width = 60
        DgvListado.Columns(9).Width = 100
        DgvListado.Columns(10).Width = 100
        DgvListado.Columns(11).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
        BtnAnular.Visible = False
		_logger.LogDebug("Formato(): BtnAnular.Visible → {Arg0}", BtnAnular.Visible)
		_logger.LogDebug("Formato(): ChkSeleccionar.CheckState → {Arg0}", ChkSeleccionar.CheckState)
        ChkSeleccionar.CheckState = False
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub
    Private Sub FormatoArticulos()
		_logger.LogDebug(">>> Entering FormatoArticulos()")
        DgvArticulos.Columns(0).Visible = False
        DgvArticulos.Columns(1).Visible = False
        DgvArticulos.Columns(2).Width = 100
        DgvArticulos.Columns(3).Width = 100
        DgvArticulos.Columns(4).Width = 150
        DgvArticulos.Columns(5).Width = 100
        DgvArticulos.Columns(6).Width = 100
        DgvArticulos.Columns(7).Width = 200
        DgvArticulos.Columns(8).Width = 100
		_logger.LogDebug("<<< Exiting FormatoArticulos()")
        DgvArticulos.Columns(9).Width = 100

    End Sub
    Private Sub Listar()
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NVenta
            DgvListado.DataSource = Neg.Listar()
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Listar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
            Me.Limpiar()
        Catch ex As Exception
			_logger.LogError("Exception in Listar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Listar()")
    End Sub

    Private Sub Buscar()
		_logger.LogDebug(">>> Entering Buscar()")
        Try
            Dim Neg As New Negocio.NVenta
            Dim Valor As String
            Valor = TxtValor.Text
			_logger.LogDebug("Buscar(): Valor → {Valor}", Valor)
            DgvListado.DataSource = Neg.Buscar(Valor)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Buscar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Buscar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Buscar()")
    End Sub
    Private Sub Limpiar()
		_logger.LogDebug(">>> Entering Limpiar()")
		_logger.LogDebug("Limpiar(): BtnInsertar.Visible → {Arg0}", BtnInsertar.Visible)
		_logger.LogDebug("Limpiar(): TxtValor.Text → {Arg0}", TxtValor.Text)
		_logger.LogDebug("Limpiar(): TxtId.Text → {Arg0}", TxtId.Text)
		_logger.LogDebug("Limpiar(): TxtCodigo.Text → {Arg0}", TxtCodigo.Text)
		_logger.LogDebug("Limpiar(): TxtIdCliente.Text → {Arg0}", TxtIdCliente.Text)
		_logger.LogDebug("Limpiar(): TxtNombreCliente.Text → {Arg0}", TxtNombreCliente.Text)
		_logger.LogDebug("Limpiar(): TxtSerieComprobante.Text → {Arg0}", TxtSerieComprobante.Text)
		_logger.LogDebug("Limpiar(): TxtNumComprobante.Text → {Arg0}", TxtNumComprobante.Text)
        BtnInsertar.Visible = True
        TxtValor.Text = ""
        TxtId.Text = ""
        TxtCodigo.Text = ""
        TxtIdCliente.Text = ""
        TxtNombreCliente.Text = ""
        TxtSerieComprobante.Text = ""
        TxtNumComprobante.Text = ""
        DtDetalle.Clear()
        TxtSubTotal.Text = 0
		_logger.LogDebug("Limpiar(): TxtSubTotal.Text → {Arg0}", TxtSubTotal.Text)
		_logger.LogDebug("Limpiar(): TxtTotalImpuesto.Text → {Arg0}", TxtTotalImpuesto.Text)
		_logger.LogDebug("Limpiar(): TxtTotal.Text → {Arg0}", TxtTotal.Text)
        TxtTotalImpuesto.Text = 0
        TxtTotal.Text = 0
		_logger.LogDebug("<<< Exiting Limpiar()")
    End Sub
    Private Sub CrearTablaDetalle()
		_logger.LogDebug(">>> Entering CrearTablaDetalle()")
        Me.DtDetalle = New DataTable("Detalle")
        Me.DtDetalle.Columns.Add("idarticulo", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("codigo", System.Type.GetType("System.String"))
        Me.DtDetalle.Columns.Add("articulo", System.Type.GetType("System.String"))
        Me.DtDetalle.Columns.Add("stock", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("cantidad", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("precio", System.Type.GetType("System.Decimal"))
        Me.DtDetalle.Columns.Add("descuento", System.Type.GetType("System.Decimal"))
        Me.DtDetalle.Columns.Add("importe", System.Type.GetType("System.Decimal"))

        DgvDetalle.DataSource = Me.DtDetalle
		_logger.LogDebug("CrearTablaDetalle(): DgvDetalle.DataSource → {Arg0}", DgvDetalle.DataSource)
        DgvDetalle.Columns(0).Visible = False
        DgvDetalle.Columns(1).HeaderText = "CODIGO"
        DgvDetalle.Columns(1).Width = 100
        DgvDetalle.Columns(2).HeaderText = "ARTICULO"
        DgvDetalle.Columns(2).Width = 200
        DgvDetalle.Columns(3).HeaderText = "STOCK"
        DgvDetalle.Columns(3).Width = 100
        DgvDetalle.Columns(4).HeaderText = "CANTIDAD"
        DgvDetalle.Columns(4).Width = 100
        DgvDetalle.Columns(5).HeaderText = "PRECIO"
        DgvDetalle.Columns(5).Width = 100
        DgvDetalle.Columns(6).HeaderText = "DESCUENTO"
        DgvDetalle.Columns(6).Width = 100
        DgvDetalle.Columns(7).HeaderText = "IMPORTE"
        DgvDetalle.Columns(7).Width = 100

        DgvDetalle.Columns(1).ReadOnly = True
        DgvDetalle.Columns(2).ReadOnly = True
        DgvDetalle.Columns(3).ReadOnly = True
        DgvDetalle.Columns(7).ReadOnly = True
		_logger.LogDebug("<<< Exiting CrearTablaDetalle()")
    End Sub
    Private Sub AgregarDetalle(Fila As Entidades.Articulo)
		_logger.LogDebug(">>> Entering AgregarDetalle(Fila={Fila})", Fila)
        Dim Agregar As Boolean = True

        For Each FilaTemp As DataGridViewRow In DgvDetalle.Rows
            If (Convert.ToInt32(FilaTemp.Cells("idarticulo").Value) = Convert.ToInt32(Fila.IdArticulo)) Then
                Agregar = False
				_logger.LogDebug("AgregarDetalle(Fila={Fila}): Agregar → {Agregar}", Fila, Agregar)
                MsgBox("El artículo ya ha sido agregado", vbOKOnly + vbCritical, "Error agregando detalles")
            End If
        Next
        If (Agregar) Then
            Dim Row As DataRow
            Row = Me.DtDetalle.NewRow()
			_logger.LogDebug("AgregarDetalle(Fila={Fila}): Row → {Row}", Fila, Row)
            Row("idarticulo") = Convert.ToString(Fila.IdArticulo)
            Row("codigo") = Convert.ToString(Fila.Codigo)
            Row("articulo") = Convert.ToString(Fila.Nombre)
            Row("stock") = Convert.ToString(Fila.Stock)
            Row("cantidad") = Convert.ToString(1)
            Row("precio") = Convert.ToString(Fila.PrecioVenta)
            Row("descuento") = Convert.ToString(0)
            Row("importe") = Convert.ToString(Fila.PrecioVenta)
            Me.DtDetalle.Rows.Add(Row)
            Me.CalcularTotales()
        End If
		_logger.LogDebug("<<< Exiting AgregarDetalle(Fila={Fila})", Fila)
    End Sub
    Private Sub CalcularTotales()
		_logger.LogDebug(">>> Entering CalcularTotales()")
		_logger.LogDebug("CalcularTotales(): Total → {Total}", Total)
        Dim Total As Decimal = 0
        Dim SubTotal As Decimal = 0
        Dim TotalImpuesto As Decimal = 0

        For Each FilaTemp As DataGridViewRow In DgvDetalle.Rows
            Total += CDec(FilaTemp.Cells("importe").Value)
        Next

        SubTotal = Math.Round((Total / (1 + TxtImpuesto.Text)), 2)
		_logger.LogDebug("CalcularTotales(): SubTotal → {SubTotal}", SubTotal)
		_logger.LogDebug("CalcularTotales(): TxtTotal.Text → {Arg0}", TxtTotal.Text)
		_logger.LogDebug("CalcularTotales(): TxtSubTotal.Text → {Arg0}", TxtSubTotal.Text)
        TxtTotal.Text = Total
        TxtSubTotal.Text = SubTotal
        TxtTotalImpuesto.Text = CStr(Total - SubTotal)
		_logger.LogDebug("<<< Exiting CalcularTotales()")

    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		_logger.LogDebug(">>> Entering BtnBuscar_Click(sender={Sender},e={E})", sender, e)
        Me.Buscar()
		_logger.LogDebug("<<< Exiting BtnBuscar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnBuscarCliente_Click(sender As Object, e As EventArgs) Handles BtnBuscarCliente.Click
		_logger.LogDebug(">>> Entering BtnBuscarCliente_Click(sender={Sender},e={E})", sender, e)
        FrmCliente_Venta.ShowDialog()
        TxtIdCliente.Text = Variables.IdCliente
		_logger.LogDebug("BtnBuscarCliente_Click(sender={Sender},e={E}): TxtIdCliente.Text → {Arg2}", sender, e, TxtIdCliente.Text)
		_logger.LogDebug("BtnBuscarCliente_Click(sender={Sender},e={E}): TxtNombreCliente.Text → {Arg2}", sender, e, TxtNombreCliente.Text)
        TxtNombreCliente.Text = Variables.NombreCliente
		_logger.LogDebug("<<< Exiting BtnBuscarCliente_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TxtCodigo_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtCodigo.KeyDown
		_logger.LogDebug(">>> Entering TxtCodigo_KeyDown(sender={Sender},e={E})", sender, e)
        If (e.KeyCode = Keys.Enter) Then
            Try
                Dim Neg As New Negocio.NArticulo
                Dim Obj As New Entidades.Articulo
                Obj = Neg.BuscarCodigoVenta(TxtCodigo.Text)
				_logger.LogDebug("TxtCodigo_KeyDown(sender={Sender},e={E}): Obj → {Obj}", sender, e, Obj)
                If (Obj Is Nothing) Then
                    MsgBox("No existe artículo con ese código de barras", vbOKOnly + vbCritical, "NO existe artículo")
                Else
                    Me.AgregarDetalle(Obj)
                End If
            Catch ex As Exception
				_logger.LogError("Exception in TxtCodigo_KeyDown(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
                MsgBox(ex.Message)
            End Try
        End If
		_logger.LogDebug("<<< Exiting TxtCodigo_KeyDown(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnBuscarArticulos_Click(sender As Object, e As EventArgs) Handles BtnBuscarArticulos.Click
		_logger.LogDebug(">>> Entering BtnBuscarArticulos_Click(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("BtnBuscarArticulos_Click(sender={Sender},e={E}): PanelArticulos.Visible → {Arg2}", sender, e, PanelArticulos.Visible)
        PanelArticulos.Visible = True
		_logger.LogDebug("<<< Exiting BtnBuscarArticulos_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCerrar_Click(sender As Object, e As EventArgs) Handles BtnCerrar.Click
		_logger.LogDebug(">>> Entering BtnCerrar_Click(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("BtnCerrar_Click(sender={Sender},e={E}): PanelArticulos.Visible → {Arg2}", sender, e, PanelArticulos.Visible)
        PanelArticulos.Visible = False
		_logger.LogDebug("<<< Exiting BtnCerrar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnBuscarArticulosDetalle_Click(sender As Object, e As EventArgs) Handles BtnBuscarArticulosDetalle.Click
		_logger.LogDebug(">>> Entering BtnBuscarArticulosDetalle_Click(sender={Sender},e={E})", sender, e)
        Try
            Dim Neg As New Negocio.NArticulo
            Dim Valor As String
            Valor = TxtBuscarArticulos.Text
			_logger.LogDebug("BtnBuscarArticulosDetalle_Click(sender={Sender},e={E}): Valor → {Valor}", sender, e, Valor)
            DgvArticulos.DataSource = Neg.BuscarVenta(Valor)
            LblTotalArticulos.Text = "Total Artículos: " & DgvArticulos.DataSource.Rows.Count
			_logger.LogDebug("BtnBuscarArticulosDetalle_Click(sender={Sender},e={E}): LblTotalArticulos.Text → {Arg2}", sender, e, LblTotalArticulos.Text)
            Me.FormatoArticulos()
        Catch ex As Exception
			_logger.LogError("Exception in BtnBuscarArticulosDetalle_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting BtnBuscarArticulosDetalle_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvArticulos_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvArticulos.CellDoubleClick
        Try
            Dim Obj As New Entidades.Articulo With {
                .IdArticulo = DgvArticulos.SelectedCells.Item(0).Value,
                .Codigo = DgvArticulos.SelectedCells.Item(3).Value,
                .Nombre = DgvArticulos.SelectedCells.Item(4).Value,
                .PrecioVenta = DgvArticulos.SelectedCells.Item(5).Value,
                .Stock = DgvArticulos.SelectedCells.Item(6).Value
				_logger.LogDebug(">>> Entering DgvArticulos_CellDoubleClick(sender={Sender},e={E})", sender, e)
            }
            Me.AgregarDetalle(Obj)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub DgvDetalle_CellEndEdit(sender As Object, e As DataGridViewCellEventArgs) Handles DgvDetalle.CellEndEdit
		_logger.LogDebug(">>> Entering DgvDetalle_CellEndEdit(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Fila → {Fila}", sender, e, Fila)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Precio → {Precio}", sender, e, Precio)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Cantidad → {Cantidad}", sender, e, Cantidad)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Descuento → {Descuento}", sender, e, Descuento)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Stock → {Stock}", sender, e, Stock)
		_logger.LogDebug("DgvDetalle_CellEndEdit(sender={Sender},e={E}): Articulo → {Articulo}", sender, e, Articulo)
        Dim Fila As DataGridViewRow = CType(DgvDetalle.Rows(e.RowIndex), DataGridViewRow)
        Dim Precio As Decimal = Fila.Cells("precio").Value
        Dim Cantidad As Integer = Fila.Cells("cantidad").Value
        Dim Descuento As Decimal = Fila.Cells("descuento").Value
        Dim Stock As Integer = Fila.Cells("stock").Value
        Dim Articulo As String = Fila.Cells("articulo").Value

        If (Cantidad > Stock) Then
            Cantidad = Stock
            MsgBox("La cantidad de venta del artículo " & Articulo & " supera el stock disponible " & Stock, vbOKOnly + vbCritical, "Stock insuficiente")
        End If

        Fila.Cells("cantidad").Value = Cantidad
        Fila.Cells("importe").Value = (Precio * Cantidad) - Descuento
        Me.CalcularTotales()
		_logger.LogDebug("<<< Exiting DgvDetalle_CellEndEdit(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvDetalle_RowsRemoved(sender As Object, e As DataGridViewRowsRemovedEventArgs) Handles DgvDetalle.RowsRemoved
		_logger.LogDebug(">>> Entering DgvDetalle_RowsRemoved(sender={Sender},e={E})", sender, e)
        Me.CalcularTotales()
		_logger.LogDebug("<<< Exiting DgvDetalle_RowsRemoved(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnInsertar_Click(sender As Object, e As EventArgs) Handles BtnInsertar.Click
		_logger.LogDebug(">>> Entering BtnInsertar_Click(sender={Sender},e={E})", sender, e)
        Try
            If (TxtIdCliente.Text <> "" And CboTipoComprobante.Text <> "" And TxtNumComprobante.Text <> "" And DtDetalle.Rows.Count > 0) Then
                Dim Obj As New Entidades.Venta
                Dim Neg As New Negocio.NVenta

                Obj.IdUsuario = Variables.IdUsuario
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.IdUsuario → {Arg2}", sender, e, Obj.IdUsuario)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.IdCliente → {Arg2}", sender, e, Obj.IdCliente)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.TipoComprobante → {Arg2}", sender, e, Obj.TipoComprobante)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.SerieComprobante → {Arg2}", sender, e, Obj.SerieComprobante)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.NumComprobante → {Arg2}", sender, e, Obj.NumComprobante)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.Impuesto → {Arg2}", sender, e, Obj.Impuesto)
				_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.Total → {Arg2}", sender, e, Obj.Total)
                Obj.IdCliente = TxtIdCliente.Text
                Obj.TipoComprobante = CboTipoComprobante.Text
                Obj.SerieComprobante = TxtSerieComprobante.Text
                Obj.NumComprobante = TxtNumComprobante.Text
                Obj.Impuesto = TxtImpuesto.Text
                Obj.Total = TxtTotal.Text

                If (Neg.Insertar(Obj, DtDetalle)) Then
                    MsgBox("Se ha registrado correctamente", vbOKOnly + vbInformation, "Registro correcto")
                    Me.Listar()
                Else
                    MsgBox("No se ha podido registrar", vbOKOnly + vbCritical, "Registro incorrecto")
                End If

            Else
                MsgBox("Rellene todos los campos obligatorios, agregue al menos un detalle", vbOKOnly + vbCritical, "Falta Ingresar datos")
            End If

        Catch ex As Exception
			_logger.LogError("Exception in BtnInsertar_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting BtnInsertar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCerrarM_Click(sender As Object, e As EventArgs) Handles BtnCerrarM.Click
		_logger.LogDebug(">>> Entering BtnCerrarM_Click(sender={Sender},e={E})", sender, e)
		_logger.LogDebug("BtnCerrarM_Click(sender={Sender},e={E}): PanelMostrar.Visible → {Arg2}", sender, e, PanelMostrar.Visible)
        PanelMostrar.Visible = False
		_logger.LogDebug("<<< Exiting BtnCerrarM_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		_logger.LogDebug(">>> Entering DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
        Try
            Dim Neg As New Negocio.NVenta
            DgvMostrarDetalle.DataSource = Neg.ListarDetalle(DgvListado.SelectedCells.Item(1).Value)

            Dim Total As Decimal = 0
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): Total → {Total}", sender, e, Total)
            Dim SubTotal As Decimal = 0
            Dim TotalImpuesto As Decimal = 0

            Total = DgvListado.SelectedCells.Item(10).Value
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): SubTotal → {SubTotal}", sender, e, SubTotal)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): TotalImpuesto → {TotalImpuesto}", sender, e, TotalImpuesto)
            SubTotal = Math.Round(Total / (1 + DgvListado.SelectedCells.Item(9).Value), 2)
            TotalImpuesto = Total - SubTotal

            LblTotalM.Text = Total
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblTotalM.Text → {Arg2}", sender, e, LblTotalM.Text)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblTotalImpuestoM.Text → {Arg2}", sender, e, LblTotalImpuestoM.Text)
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): LblSubTotalM.Text → {Arg2}", sender, e, LblSubTotalM.Text)
            LblTotalImpuestoM.Text = TotalImpuesto
            LblSubTotalM.Text = SubTotal

            PanelMostrar.Visible = True
			_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): PanelMostrar.Visible → {Arg2}", sender, e, PanelMostrar.Visible)
        Catch ex As Exception
			_logger.LogError("Exception in DgvListado_CellDoubleClick(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		_logger.LogDebug(">>> Entering BtnCancelar_Click(sender={Sender},e={E})", sender, e)
        Me.Limpiar()
        TabGeneral.SelectedIndex = 0
		_logger.LogDebug("BtnCancelar_Click(sender={Sender},e={E}): TabGeneral.SelectedIndex → {Arg2}", sender, e, TabGeneral.SelectedIndex)
		_logger.LogDebug("<<< Exiting BtnCancelar_Click(sender={Sender},e={E})", sender, e)
    End Sub
    Private Sub ChkSeleccionar_CheckedChanged(sender As Object, e As EventArgs) Handles ChkSeleccionar.CheckedChanged
		_logger.LogDebug(">>> Entering ChkSeleccionar_CheckedChanged(sender={Sender},e={E})", sender, e)
        If ChkSeleccionar.CheckState = CheckState.Checked Then
            DgvListado.Columns.Item("Seleccionar").Visible = True
            BtnAnular.Visible = True
			_logger.LogDebug("ChkSeleccionar_CheckedChanged(sender={Sender},e={E}): BtnAnular.Visible → {Arg2}", sender, e, BtnAnular.Visible)
        Else
            DgvListado.Columns.Item("Seleccionar").Visible = False
            BtnAnular.Visible = False
        End If
		_logger.LogDebug("<<< Exiting ChkSeleccionar_CheckedChanged(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvListado_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellContentClick
		_logger.LogDebug(">>> Entering DgvListado_CellContentClick(sender={Sender},e={E})", sender, e)
        If e.ColumnIndex = DgvListado.Columns.Item("Seleccionar").Index Then
            Dim chkcell As DataGridViewCheckBoxCell = DgvListado.Rows(e.RowIndex).Cells("Seleccionar")
			_logger.LogDebug("DgvListado_CellContentClick(sender={Sender},e={E}): chkcell → {Chkcell}", sender, e, chkcell)
			_logger.LogDebug("DgvListado_CellContentClick(sender={Sender},e={E}): chkcell.Value → {Arg2}", sender, e, chkcell.Value)
            chkcell.Value = Not chkcell.Value
        End If
		_logger.LogDebug("<<< Exiting DgvListado_CellContentClick(sender={Sender},e={E})", sender, e)

    End Sub

    Private Sub BtnAnular_Click(sender As Object, e As EventArgs) Handles BtnAnular.Click
		_logger.LogDebug(">>> Entering BtnAnular_Click(sender={Sender},e={E})", sender, e)
        If (MsgBox("Estas seguro de Anular las ventas seleccionados?", vbYesNo + vbQuestion, "Anular Ventas") = vbYes) Then
            Try
                Dim Neg As New Negocio.NVenta
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					_logger.LogDebug("BtnAnular_Click(sender={Sender},e={E}): marcado → {Marcado}", sender, e, marcado)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						_logger.LogDebug("BtnAnular_Click(sender={Sender},e={E}): OneKey → {OneKey}", sender, e, OneKey)
                        Neg.Anular(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				_logger.LogError("Exception in BtnAnular_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
                MsgBox(ex.Message)
            End Try
        End If
		_logger.LogDebug("<<< Exiting BtnAnular_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub FrmVenta_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmVenta_Load(sender={Sender},e={E})", sender, e)
        Me.Listar()
        Me.CrearTablaDetalle()
		_logger.LogDebug("<<< Exiting FrmVenta_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnVerComprobante_Click(sender As Object, e As EventArgs) Handles BtnVerComprobante.Click
		_logger.LogDebug(">>> Entering BtnVerComprobante_Click(sender={Sender},e={E})", sender, e)
        Try
            Variables.IdVenta = DgvListado.SelectedCells.Item(1).Value
            'FrmReporteComprobanteVenta.ShowDialog()
        Catch ex As Exception
			_logger.LogError("Exception in BtnVerComprobante_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting BtnVerComprobante_Click(sender={Sender},e={E})", sender, e)
    End Sub
End Class