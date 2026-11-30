Option Explicit On
Option Strict Off

Imports System.Data
Imports Microsoft.VisualBasic.FileIO
Imports System.IO
Imports System.Text

Public Class FrmExportBeginningData
    Public UserCode As String = "USER"
    Public BackColorAll As Color = Color.LightSeaGreen
    Dim ObjCD As New Core_Module.ClsCekData
    Dim EndDateCutOff As Date = Me.ObjCD.GetLastDateOfTheYear(Now.Date)

    Private Sub btnClose_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnClose.Click
        Me.Close()
    End Sub

    Private Sub FrmExportBeginningData_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Control.CheckForIllegalCrossThreadCalls = False
        Catch ex As Exception
            MsgBox(ex.Message, MsgBoxStyle.Critical, "Error")
        End Try
    End Sub

    Private Sub btnExportProduct_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportProduct.Click
        Dim TblExportProduct As New DseExportBeginningData.Export_ProductDataTable
        Try
            Me.ExportBalanceProduct(TblExportProduct)
            Me.ExportToCSV(TblExportProduct, "Beginning Product")
        Catch ex As Exception
            MsgBox(ex.Message, MsgBoxStyle.Critical, "Error")
        End Try
    End Sub

    Private Sub btnExportAP_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportAP.Click

    End Sub

    Private Sub btnExportAR_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportAR.Click

    End Sub

    Private Sub btnExportSalesReturn_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportSalesReturn.Click

    End Sub

    Private Sub btnExportPurchaseReturn_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportPurchaseReturn.Click

    End Sub

    Private Sub btnExportSalesDP_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportSalesDP.Click

    End Sub

    Private Sub btnExportPurchaseDP_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportPurchaseDP.Click

    End Sub

    Private Sub btnExportSO_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportSO.Click

    End Sub

    Private Sub btnExportPO_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportPO.Click

    End Sub

    Private Sub btnExportCreditNote_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportCreditNote.Click

    End Sub

    Private Sub btnExportDebitNote_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnExportDebitNote.Click

    End Sub

    Private Sub ExportToCSV(ByVal dt As DataTable, ByVal defaultFileName As String)
        Try
            If dt Is Nothing OrElse dt.Rows.Count = 0 Then
                MessageBox.Show("No data to export.")
                Exit Sub
            End If

            With SaveFileDialog1
                .Filter = "CSV Files (*.csv)|*.csv"
                .Title = "Export CSV"
                .FileName = defaultFileName
                .DefaultExt = "csv"
                .AddExtension = True
                .OverwritePrompt = True
            End With

            If SaveFileDialog1.ShowDialog() = DialogResult.OK Then
                Dim sb As New System.Text.StringBuilder
                ' Header
                For i As Integer = 0 To dt.Columns.Count - 1
                    If i > 0 Then sb.Append(";")
                    sb.Append("""" & dt.Columns(i).ColumnName.Replace("""", """""") & """")
                Next
                sb.AppendLine()
                ' Data
                For Each dr As DataRow In dt.Rows
                    For i As Integer = 0 To dt.Columns.Count - 1
                        If i > 0 Then sb.Append(";")
                        Dim value As String = ""
                        If Not IsDBNull(dr(i)) Then
                            value = Convert.ToString(dr(i))
                        End If
                        sb.Append("""" & value.Replace("""", """""") & """")
                    Next
                    sb.AppendLine()
                Next
                System.IO.File.WriteAllText(SaveFileDialog1.FileName, sb.ToString(), System.Text.Encoding.UTF8)
                MessageBox.Show("Export CSV successfully.")
            End If

        Catch ex As Exception
            MsgBox(ex.Message, MsgBoxStyle.Critical, "Error")
        End Try
    End Sub

    Private Sub ExportBalanceProduct(ByVal TblExportProduct As DseExportBeginningData.Export_ProductDataTable)
        Dim rowExport As DseExportBeginningData.Export_ProductDataTable
        Dim dtaClosing As New DseExportBeginningDataTableAdapters.tbltrans_purchase_closing_item_detailTableAdapter
        Dim tblClosing As New DseExportBeginningData.tbltrans_purchase_closing_item_detailDataTable
        Dim rowClosing As DseExportBeginningData.tbltrans_purchase_closing_item_detailRow
        Try
            TblExportProduct.Rows.Clear()
            'ambil closing terakhir
            dtaClosing.Connection.ConnectionString = Core_Module.GetConstring
            dtaClosing.Fill(tblClosing, Me.EndDateCutOff, 3) 'end date

        Catch ex As Exception
            MsgBox(ex.Message, MsgBoxStyle.Critical, "Error")
        End Try
    End Sub
End Class