Imports Microsoft.Extensions.Logging
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
﻿Public Class FrmCategoria
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 100
        DgvListado.Columns(2).Width = 150
        DgvListado.Columns(3).Width = 400
        DgvListado.Columns(4).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
        BtnEliminar.Visible = False
		_logger.LogDebug("Formato(): BtnEliminar.Visible → {Arg0}", BtnEliminar.Visible)
		_logger.LogDebug("Formato(): BtnActivar.Visible → {Arg0}", BtnActivar.Visible)
		_logger.LogDebug("Formato(): BtnDesactivar.Visible → {Arg0}", BtnDesactivar.Visible)
		_logger.LogDebug("Formato(): ChkSeleccionar.CheckState → {Arg0}", ChkSeleccionar.CheckState)
        BtnActivar.Visible = False
        BtnDesactivar.Visible = False
        ChkSeleccionar.CheckState = False
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NCategoria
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
            Dim Neg As New Negocio.NCategoria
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
		_logger.LogDebug("Limpiar(): BtnActualizar.Visible → {Arg0}", BtnActualizar.Visible)
		_logger.LogDebug("Limpiar(): TxtValor.Text → {Arg0}", TxtValor.Text)
		_logger.LogDebug("Limpiar(): TxtId.Text → {Arg0}", TxtId.Text)
		_logger.LogDebug("Limpiar(): TxtNombre.Text → {Arg0}", TxtNombre.Text)
		_logger.LogDebug("Limpiar(): TxtDescripcion.Text → {Arg0}", TxtDescripcion.Text)
        BtnInsertar.Visible = True
        BtnActualizar.Visible = False
        TxtValor.Text = ""
        TxtId.Text = ""
        TxtNombre.Text = ""
        TxtDescripcion.Text = ""
		_logger.LogDebug("<<< Exiting Limpiar()")
    End Sub

    Private Sub FrmCategoria_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		_logger.LogDebug(">>> Entering FrmCategoria_Load(sender={Sender},e={E})", sender, e)
        Me.Listar()
		_logger.LogDebug("<<< Exiting FrmCategoria_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		_logger.LogDebug(">>> Entering BtnBuscar_Click(sender={Sender},e={E})", sender, e)
        Me.Buscar()
		_logger.LogDebug("<<< Exiting BtnBuscar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnInsertar_Click(sender As Object, e As EventArgs) Handles BtnInsertar.Click
		_logger.LogDebug(">>> Entering BtnInsertar_Click(sender={Sender},e={E})", sender, e)
        If Me.ValidateChildren = True And TxtNombre.Text <> "" Then
            Dim Obj As New Entidades.Categoria
            Dim Neg As New Negocio.NCategoria

            Obj.Nombre = TxtNombre.Text
			_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.Nombre → {Arg2}", sender, e, Obj.Nombre)
			_logger.LogDebug("BtnInsertar_Click(sender={Sender},e={E}): Obj.Descripcion → {Arg2}", sender, e, Obj.Descripcion)
            Obj.Descripcion = TxtDescripcion.Text

            If (Neg.Insertar(Obj)) Then
                MsgBox("Se ha registrado correctamente", vbOKOnly + vbInformation, "Registro correcto")
                Me.Listar()
            Else
                MsgBox("No se ha podido registrar", vbOKOnly + vbCritical, "Registro incorrecto")
            End If
        Else
            MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
        End If
		_logger.LogDebug("<<< Exiting BtnInsertar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		_logger.LogDebug(">>> Entering BtnCancelar_Click(sender={Sender},e={E})", sender, e)
        Me.Limpiar()
        TabGeneral.SelectedIndex = 0
		_logger.LogDebug("BtnCancelar_Click(sender={Sender},e={E}): TabGeneral.SelectedIndex → {Arg2}", sender, e, TabGeneral.SelectedIndex)
		_logger.LogDebug("<<< Exiting BtnCancelar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub TxtNombre_Validating(sender As Object, e As System.ComponentModel.CancelEventArgs) Handles TxtNombre.Validating
		_logger.LogDebug(">>> Entering TxtNombre_Validating(sender={Sender},e={E})", sender, e)
        If DirectCast(sender, TextBox).Text.Length > 0 Then
            Me.ErrorIcono.SetError(sender, "")
        Else
            Me.ErrorIcono.SetError(sender, "Ingrese el nombre de la categoría porfavor, este dato es obligatorio")
        End If
		_logger.LogDebug("<<< Exiting TxtNombre_Validating(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		_logger.LogDebug(">>> Entering DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
        TxtId.Text = DgvListado.SelectedCells.Item(1).Value
        TxtNombre.Text = DgvListado.SelectedCells.Item(2).Value
        TxtDescripcion.Text = DgvListado.SelectedCells.Item(3).Value
        BtnInsertar.Visible = False
		_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): BtnInsertar.Visible → {Arg2}", sender, e, BtnInsertar.Visible)
		_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): BtnActualizar.Visible → {Arg2}", sender, e, BtnActualizar.Visible)
		_logger.LogDebug("DgvListado_CellDoubleClick(sender={Sender},e={E}): TabGeneral.SelectedIndex → {Arg2}", sender, e, TabGeneral.SelectedIndex)
        BtnActualizar.Visible = True
        TabGeneral.SelectedIndex = 1
		_logger.LogDebug("<<< Exiting DgvListado_CellDoubleClick(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnActualizar_Click(sender As Object, e As EventArgs) Handles BtnActualizar.Click
		_logger.LogDebug(">>> Entering BtnActualizar_Click(sender={Sender},e={E})", sender, e)
        If Me.ValidateChildren = True And TxtNombre.Text <> "" And TxtId.Text <> "" Then
            Dim Obj As New Entidades.Categoria
            Dim Neg As New Negocio.NCategoria

            Obj.IdCategoria = TxtId.Text
			_logger.LogDebug("BtnActualizar_Click(sender={Sender},e={E}): Obj.IdCategoria → {Arg2}", sender, e, Obj.IdCategoria)
			_logger.LogDebug("BtnActualizar_Click(sender={Sender},e={E}): Obj.Nombre → {Arg2}", sender, e, Obj.Nombre)
			_logger.LogDebug("BtnActualizar_Click(sender={Sender},e={E}): Obj.Descripcion → {Arg2}", sender, e, Obj.Descripcion)
            Obj.Nombre = TxtNombre.Text
            Obj.Descripcion = TxtDescripcion.Text

            If (Neg.Actualizar(Obj)) Then
                MsgBox("Se ha actualizado correctamente", vbOKOnly + vbInformation, "Actualización correcta")
                Me.Listar()
                TabGeneral.SelectedIndex = 0
				_logger.LogDebug("BtnActualizar_Click(sender={Sender},e={E}): TabGeneral.SelectedIndex → {Arg2}", sender, e, TabGeneral.SelectedIndex)
            Else
                MsgBox("No se ha podido actualizar", vbOKOnly + vbCritical, "Actualización incorrecta")
            End If
        Else
            MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
        End If
		_logger.LogDebug("<<< Exiting BtnActualizar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub ChkSeleccionar_CheckedChanged(sender As Object, e As EventArgs) Handles ChkSeleccionar.CheckedChanged
		_logger.LogDebug(">>> Entering ChkSeleccionar_CheckedChanged(sender={Sender},e={E})", sender, e)
        If ChkSeleccionar.CheckState = CheckState.Checked Then
            DgvListado.Columns.Item("Seleccionar").Visible = True
            BtnEliminar.Visible = True
			_logger.LogDebug("ChkSeleccionar_CheckedChanged(sender={Sender},e={E}): BtnEliminar.Visible → {Arg2}", sender, e, BtnEliminar.Visible)
			_logger.LogDebug("ChkSeleccionar_CheckedChanged(sender={Sender},e={E}): BtnActivar.Visible → {Arg2}", sender, e, BtnActivar.Visible)
			_logger.LogDebug("ChkSeleccionar_CheckedChanged(sender={Sender},e={E}): BtnDesactivar.Visible → {Arg2}", sender, e, BtnDesactivar.Visible)
            BtnActivar.Visible = True
            BtnDesactivar.Visible = True
        Else
            DgvListado.Columns.Item("Seleccionar").Visible = False
            BtnEliminar.Visible = False
            BtnActivar.Visible = False
            BtnDesactivar.Visible = False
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

    Private Sub BtnEliminar_Click(sender As Object, e As EventArgs) Handles BtnEliminar.Click
		_logger.LogDebug(">>> Entering BtnEliminar_Click(sender={Sender},e={E})", sender, e)
        If (MsgBox("Estas seguro de eliminar los registros seleccionados?", vbYesNo + vbQuestion, "Eliminar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					_logger.LogDebug("BtnEliminar_Click(sender={Sender},e={E}): marcado → {Marcado}", sender, e, marcado)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						_logger.LogDebug("BtnEliminar_Click(sender={Sender},e={E}): OneKey → {OneKey}", sender, e, OneKey)
                        Neg.Eliminar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				_logger.LogError("Exception in BtnEliminar_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
                MsgBox(ex.Message)
            End Try
        End If
		_logger.LogDebug("<<< Exiting BtnEliminar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnActivar_Click(sender As Object, e As EventArgs) Handles BtnActivar.Click
		_logger.LogDebug(">>> Entering BtnActivar_Click(sender={Sender},e={E})", sender, e)
        If (MsgBox("Estas seguro de activar los registros seleccionados?", vbYesNo + vbQuestion, "Activar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					_logger.LogDebug("BtnActivar_Click(sender={Sender},e={E}): marcado → {Marcado}", sender, e, marcado)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						_logger.LogDebug("BtnActivar_Click(sender={Sender},e={E}): OneKey → {OneKey}", sender, e, OneKey)
                        Neg.Activar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				_logger.LogError("Exception in BtnActivar_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
                MsgBox(ex.Message)
            End Try
        End If
		_logger.LogDebug("<<< Exiting BtnActivar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnDesactivar_Click(sender As Object, e As EventArgs) Handles BtnDesactivar.Click
		_logger.LogDebug(">>> Entering BtnDesactivar_Click(sender={Sender},e={E})", sender, e)
        If (MsgBox("Estas seguro de desactivar los registros seleccionados?", vbYesNo + vbQuestion, "Desactivar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					_logger.LogDebug("BtnDesactivar_Click(sender={Sender},e={E}): marcado → {Marcado}", sender, e, marcado)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						_logger.LogDebug("BtnDesactivar_Click(sender={Sender},e={E}): OneKey → {OneKey}", sender, e, OneKey)
                        Neg.Desactivar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				_logger.LogError("Exception in BtnDesactivar_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
                MsgBox(ex.Message)
            End Try
        End If
		_logger.LogDebug("<<< Exiting BtnDesactivar_Click(sender={Sender},e={E})", sender, e)
    End Sub
End Class