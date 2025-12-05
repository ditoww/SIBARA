Imports System.IO
Imports MySql.Data.MySqlClient

Public Class Form5
    Private currentId As Integer = 0

    Private connString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"
    Private Conn As MySqlConnection
    Private Cmd As MySqlCommand
    Private Da As MySqlDataAdapter
    Private Ds As DataSet
    Private Query As String

    Private Sub Form5_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        UpdateStokBarang()
        LoadDataBarang()
        SetupDataGridView()
    End Sub

    Private Sub OpenConnection()
        Conn = New MySqlConnection(connString)
        If Conn.State = ConnectionState.Closed Then Conn.Open()
    End Sub

    Private Sub CloseConnection()
        If Conn IsNot Nothing AndAlso Conn.State = ConnectionState.Open Then Conn.Close()
    End Sub

    ' ========================================================
    ' UPDATE STOK DIPINJAM + STOK TERSEDIA (SESUAI DATABASE)
    ' ========================================================
    Private Sub UpdateStokBarang()
        Try
            OpenConnection()

            ' SESUAIKAN DENGAN STRUKTUR DATABASE
            ' tb_barang: id_barang (bukan id)
            ' tb_peminjaman: barang_id (sesuai dengan id_barang di tb_barang)
            Dim updateQuery As String = "
                UPDATE tb_barang 
                SET 
                    sedang_dipinjam = (
                        SELECT COALESCE(SUM(jumlah), 0) 
                        FROM tb_peminjaman 
                        WHERE barang_id = id_barang AND status = 'dipinjam'
                    ),
                    stok_tersedia = stok - (
                        SELECT COALESCE(SUM(jumlah), 0) 
                        FROM tb_peminjaman 
                        WHERE barang_id = id_barang AND status = 'dipinjam'
                    ) - rusak
            "

            Cmd = New MySqlCommand(updateQuery, Conn)
            Cmd.ExecuteNonQuery()
            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Gagal memperbarui stok barang: " & ex.Message)
        End Try
    End Sub

    ' ========================================================
    ' LOAD DATA BARANG (SESUAI DATABASE)
    ' ========================================================
    Private Sub LoadDataBarang(Optional searchKeyword As String = "")
        Try
            OpenConnection()

            If String.IsNullOrEmpty(searchKeyword) Then
                Query = "
                    SELECT 
                        id_barang, 
                        kode_barang, 
                        nama_barang, 
                        kategori, 
                        stok, 
                        sedang_dipinjam, 
                        stok_tersedia, 
                        rusak,
                        deskripsi
                    FROM tb_barang 
                    ORDER BY nama_barang
                "
            Else
                Query = "
                    SELECT 
                        id_barang, 
                        kode_barang, 
                        nama_barang, 
                        kategori, 
                        stok, 
                        sedang_dipinjam, 
                        stok_tersedia, 
                        rusak,
                        deskripsi
                    FROM tb_barang
                    WHERE kode_barang LIKE @keyword OR nama_barang LIKE @keyword
                    ORDER BY nama_barang
                "
            End If

            Cmd = New MySqlCommand(Query, Conn)

            If Not String.IsNullOrEmpty(searchKeyword) Then
                Cmd.Parameters.AddWithValue("@keyword", "%" & searchKeyword & "%")
            End If

            Da = New MySqlDataAdapter(Cmd)
            Ds = New DataSet()
            Da.Fill(Ds, "barang")

            DataGridView1.DataSource = Ds.Tables("barang")
            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try
    End Sub

    Private Sub SetupDataGridView()
        DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        DataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        DataGridView1.ReadOnly = True

        If DataGridView1.Columns.Count > 0 Then
            ' Sesuaikan dengan nama kolom di database
            DataGridView1.Columns("id_barang").Visible = False
            DataGridView1.Columns("kode_barang").HeaderText = "Kode Barang"
            DataGridView1.Columns("nama_barang").HeaderText = "Nama Barang"
            DataGridView1.Columns("kategori").HeaderText = "Kategori"
            DataGridView1.Columns("stok").HeaderText = "Stok Total"
            DataGridView1.Columns("sedang_dipinjam").HeaderText = "Sedang Dipinjam"
            DataGridView1.Columns("stok_tersedia").HeaderText = "Stok Tersedia"
            DataGridView1.Columns("rusak").HeaderText = "Rusak"
            DataGridView1.Columns("deskripsi").HeaderText = "Deskripsi"
        End If
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        LoadDataBarang(TextBox1.Text.Trim())
    End Sub

    Private Sub DataGridView1_SelectionChanged(sender As Object, e As EventArgs) Handles DataGridView1.SelectionChanged
        If DataGridView1.SelectedRows.Count > 0 Then
            Dim row = DataGridView1.SelectedRows(0)
            If row.Cells("id_barang").Value IsNot Nothing Then
                currentId = CInt(row.Cells("id_barang").Value)
            End If
        End If
    End Sub

    ' =============== BUTTON TAMBAH =================
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim f As New Form6()
        f.Mode = "Tambah"

        If f.ShowDialog() = DialogResult.OK Then
            UpdateStokBarang()
            LoadDataBarang()
        End If
    End Sub

    ' =============== BUTTON EDIT =================
    Private Sub PictureBox3_Click(sender As Object, e As EventArgs) Handles PictureBox3.Click
        If currentId > 0 Then
            Dim f As New Form6()
            f.Mode = "Edit"
            f.BarangId = currentId

            If f.ShowDialog() = DialogResult.OK Then
                UpdateStokBarang()
                LoadDataBarang()
            End If
        Else
            MessageBox.Show("Pilih barang terlebih dahulu!")
        End If
    End Sub

    ' =============== BUTTON HAPUS =================
    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click
        If currentId = 0 Then
            MessageBox.Show("Pilih barang yang akan dihapus!")
            Return
        End If

        If MessageBox.Show("Hapus barang ini?", "Konfirmasi", MessageBoxButtons.YesNo) = DialogResult.Yes Then
            Try
                OpenConnection()

                ' Sesuaikan dengan nama kolom primary key
                Cmd = New MySqlCommand("DELETE FROM tb_barang WHERE id_barang=@id", Conn)
                Cmd.Parameters.AddWithValue("@id", currentId)
                Cmd.ExecuteNonQuery()

                CloseConnection()
                UpdateStokBarang()
                LoadDataBarang()
                currentId = 0 ' Reset currentId setelah menghapus

            Catch ex As Exception
                MessageBox.Show("Gagal menghapus: " & ex.Message)
            End Try
        End If
    End Sub

    ' =============== REFRESH DATA + EKSPOR CSV =================
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        UpdateStokBarang()
        LoadDataBarang()

        ' Ekspor ke CSV setelah refresh
        If ExportToCSVWithDialog() Then
            MessageBox.Show("Data berhasil diperbarui dan diekspor ke CSV!")
        Else
            MessageBox.Show("Data berhasil diperbarui!")
        End If
    End Sub

    Private Function ExportToCSVWithDialog() As Boolean
        Try
            If DataGridView1.Rows.Count = 0 Then
                Return False
            End If

            Using saveFileDialog As New SaveFileDialog()
                saveFileDialog.Filter = "File CSV (*.csv)|*.csv"
                saveFileDialog.Title = "Simpan Data sebagai CSV"
                saveFileDialog.FileName = $"Data_Barang_{DateTime.Now:yyyyMMdd_HHmmss}.csv"

                If saveFileDialog.ShowDialog() = DialogResult.OK Then
                    ExportDataToFile(saveFileDialog.FileName)
                    Return True
                End If
            End Using

            Return False

        Catch ex As Exception
            MessageBox.Show($"Gagal menyimpan file: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return False
        End Try
    End Function

    Private Sub ExportDataToFile(filePath As String)
        Using writer As New StreamWriter(filePath, False, System.Text.Encoding.UTF8)
            ' Tulis header
            Dim headers As New List(Of String)
            For Each column As DataGridViewColumn In DataGridView1.Columns
                If column.Visible Then
                    headers.Add(QuoteCSV(column.HeaderText))
                End If
            Next
            writer.WriteLine(String.Join(",", headers))

            ' Tulis data
            For Each row As DataGridViewRow In DataGridView1.Rows
                If Not row.IsNewRow Then
                    Dim cells As New List(Of String)
                    For Each cell As DataGridViewCell In row.Cells
                        If DataGridView1.Columns(cell.ColumnIndex).Visible Then
                            Dim value As String = If(cell.Value Is Nothing, "", cell.Value.ToString())
                            cells.Add(QuoteCSV(value))
                        End If
                    Next
                    writer.WriteLine(String.Join(",", cells))
                End If
            Next
        End Using
    End Sub

    Private Function QuoteCSV(value As String) As String
        If String.IsNullOrEmpty(value) Then Return ""

        ' Jika mengandung koma, newline, atau quote, wrap dengan quotes
        If value.Contains(",") OrElse value.Contains("""") OrElse value.Contains(vbCr) OrElse value.Contains(vbLf) Then
            Return $"""{value.Replace("""", """""")}"""
        Else
            Return value
        End If
    End Function
End Class