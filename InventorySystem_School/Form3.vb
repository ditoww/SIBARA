Imports MySql.Data.MySqlClient

Public Class Form3

    ' ============================
    ' KONEKSI DATABASE
    ' ============================
    Private connString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"

    ' ============================
    ' FORM LOAD
    ' ============================
    Private Sub Form3_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshDashboard()
    End Sub

    ' ================================================================
    ' REFRESH OTOMATIS SAAT FORM3 AKTIF KEMBALI (SOLUSI PERMANEN)
    ' ================================================================
    Private Sub Form3_Activated(sender As Object, e As EventArgs) Handles MyBase.Activated
        RefreshDashboard()
    End Sub

    ' ============================
    ' PUBLIC FUNCTION UNTUK REFRESH
    ' ============================
    Public Sub RefreshDashboard()
        AmbilDataTotalBarang()
        AmbilDataStokTersedia()
        AmbilDataSedangDipinjam()
        AmbilDataRusak()
    End Sub

    ' ============================
    ' AMBIL TOTAL BARANG
    ' ============================
    Private Sub AmbilDataTotalBarang()
        Try
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "SELECT COALESCE(COUNT(*),0) FROM tb_barang"

                Using cmd As New MySqlCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    Dim total As Integer = If(result IsNot Nothing, Convert.ToInt32(result), 0)
                    SetLabelSafe(Label6, total.ToString())
                End Using
            End Using
        Catch
            SetLabelSafe(Label6, "0")
        End Try
    End Sub

    ' ============================
    ' AMBIL DATA STOK TERSEDIA
    ' ============================
    Private Sub AmbilDataStokTersedia()
        Try
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "SELECT COALESCE(SUM(stok_tersedia), 0) FROM tb_barang"

                Using cmd As New MySqlCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    Dim total As Integer = If(result IsNot Nothing, Convert.ToInt32(result), 0)
                    SetLabelSafe(Label7, total.ToString())
                End Using
            End Using
        Catch
            SetLabelSafe(Label7, "0")
        End Try
    End Sub

    ' ============================
    ' AMBIL DATA SEDANG DIPINJAM
    ' ============================
    Private Sub AmbilDataSedangDipinjam()
        Try
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "SELECT COALESCE(SUM(jumlah), 0) FROM tb_peminjaman WHERE status='dipinjam'"

                Using cmd As New MySqlCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    Dim total As Integer = If(result IsNot Nothing, Convert.ToInt32(result), 0)
                    SetLabelSafe(Label8, total.ToString())
                End Using
            End Using
        Catch
            SetLabelSafe(Label8, "0")
        End Try
    End Sub

    ' ============================
    ' AMBIL DATA BARANG RUSAK
    ' ============================
    Private Sub AmbilDataRusak()
        Try
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "SELECT COALESCE(SUM(rusak),0) FROM tb_barang"

                Using cmd As New MySqlCommand(query, conn)
                    Dim result = cmd.ExecuteScalar()
                    Dim total As Integer = If(result IsNot Nothing, Convert.ToInt32(result), 0)
                    SetLabelSafe(Label9, total.ToString())
                End Using
            End Using
        Catch
            SetLabelSafe(Label9, "0")
        End Try
    End Sub

    ' ============================
    ' SET LABEL SAFELY (UI THREAD)
    ' ============================
    Private Sub SetLabelSafe(lbl As Label, text As String)
        If lbl.InvokeRequired Then
            lbl.Invoke(Sub() lbl.Text = text)
        Else
            lbl.Text = text
        End If
    End Sub

    ' ============================
    ' TOMBOL DATA BARANG
    ' ============================
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Dim f As New Form5()
        f.Show()
    End Sub

    ' ============================
    ' TOMBOL DATA PEMINJAMAN
    ' ============================
    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Dim f As New Form7()
        f.Show()
    End Sub

    ' ============================
    ' TOMBOL DATA PENGEMBALIAN
    ' ============================
    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        Dim f As New Form10()
        f.Show()
    End Sub

    ' ============================
    ' EVENT-EVENT LABEL OPSIONAL
    ' ============================
    Private Sub Label6_Click(sender As Object, e As EventArgs) Handles Label6.Click
    End Sub

    Private Sub Label7_Click(sender As Object, e As EventArgs) Handles Label7.Click
    End Sub

    Private Sub Label8_Click(sender As Object, e As EventArgs) Handles Label8.Click
    End Sub

    Private Sub Label9_Click(sender As Object, e As EventArgs) Handles Label9.Click
    End Sub

    Private Sub Panel2_Paint(sender As Object, e As PaintEventArgs) Handles Panel2.Paint
    End Sub

End Class
