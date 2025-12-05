Imports MySql.Data.MySqlClient
Imports System.IO

Public Class Form7
    ' ============================
    ' VARIABEL KONEKSI DATABASE
    ' ============================
    Private connString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"
    Private Conn As MySqlConnection
    Private Cmd As MySqlCommand
    Private Da As MySqlDataAdapter
    Private Ds As DataSet
    Private Query As String

    Private Sub OpenConnection()
        Conn = New MySqlConnection(connString)
        If Conn.State = ConnectionState.Closed Then Conn.Open()
    End Sub

    Private Sub CloseConnection()
        If Conn IsNot Nothing AndAlso Conn.State = ConnectionState.Open Then Conn.Close()
    End Sub

    Private Sub Form7_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadDataPeminjaman()
        SetupDataGridView()
    End Sub

    ' ============================
    ' SETUP TAMPILAN DATAGRIDVIEW
    ' ============================
    Private Sub SetupDataGridView()
        DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        DataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        DataGridView1.ReadOnly = True

        If DataGridView1.Columns.Count > 0 Then
            DataGridView1.Columns("id_peminjaman").HeaderText = "ID"
            DataGridView1.Columns("kode_peminjaman").HeaderText = "Kode Peminjaman"
            DataGridView1.Columns("nama_peminjaman").HeaderText = "Nama Peminjam"
            DataGridView1.Columns("nama_barang").HeaderText = "Nama Barang"
            DataGridView1.Columns("jumlah").HeaderText = "Jumlah"
            DataGridView1.Columns("status").HeaderText = "Status"
            DataGridView1.Columns("tgl_pinjam").HeaderText = "Tanggal Pinjam"
            DataGridView1.Columns("tgl_kembali").HeaderText = "Tanggal Kembali"

            ' Terapkan warna baris berdasarkan status
            ApplyRowColors()
        End If
    End Sub

    ' ============================
    ' WARNA BARIS BERDASARKAN STATUS
    ' ============================
    Private Sub ApplyRowColors()
        For Each row As DataGridViewRow In DataGridView1.Rows
            If row.IsNewRow Then Continue For

            Try
                Dim status As String = row.Cells("status").Value?.ToString()

                Select Case status?.ToLower()
                    Case "dikembalikan"
                        row.DefaultCellStyle.BackColor = Color.LightGreen
                    Case "terlambat"
                        row.DefaultCellStyle.BackColor = Color.Orange
                    Case "dipinjam"
                        row.DefaultCellStyle.BackColor = Color.LightBlue
                End Select

            Catch ex As Exception
                Debug.WriteLine("Error processing row: " & ex.Message)
            End Try
        Next
    End Sub

    ' ============================
    ' LOAD DATA PEMINJAMAN - HANYA YANG BELUM DIKEMBALIKAN
    ' ============================
    Public Sub LoadDataPeminjaman()
        Try
            OpenConnection()

            ' HANYA TAMPILKAN DATA YANG STATUSNYA 'dipinjam' ATAU 'terlambat'
            Query = "SELECT p.id_peminjaman, p.kode_peminjaman, p.nama_peminjaman, 
                    b.nama_barang, p.jumlah, p.status, p.tgl_pinjam, p.tgl_kembali 
                    FROM tb_peminjaman p 
                    LEFT JOIN tb_barang b ON p.barang_id=b.id_barang
                    WHERE p.status IN ('dipinjam', 'terlambat')
                    ORDER BY p.id_peminjaman DESC"

            Cmd = New MySqlCommand(Query, Conn)
            Da = New MySqlDataAdapter(Cmd)
            Ds = New DataSet
            Da.Fill(Ds, "pinjam")

            DataGridView1.DataSource = Ds.Tables("pinjam")
            SetupDataGridView()

            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error Load Data: " & ex.Message)
            CloseConnection()
        End Try
    End Sub

    ' ============================
    ' TAMBAH DATA
    ' ============================
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim f As New Form8 With {
            .Mode = "Tambah",
            .PeminjamanId = -1
        }
        If f.ShowDialog() = DialogResult.OK Then
            LoadDataPeminjaman() ' Refresh data setelah tambah
        End If
    End Sub

    ' ============================
    ' EDIT DATA
    ' ============================
    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click
        If DataGridView1.SelectedRows.Count = 0 Then
            MessageBox.Show("Pilih data yang Mau Diedit!")
            Return
        End If

        Dim id As Integer = DataGridView1.SelectedRows(0).Cells("id_peminjaman").Value

        Dim f As New Form8 With {
            .Mode = "Edit",
            .PeminjamanId = id
        }
        If f.ShowDialog() = DialogResult.OK Then
            LoadDataPeminjaman() ' Refresh data setelah edit
        End If
    End Sub

    ' ============================
    ' FITUR CARI DATA - HANYA YANG BELUM DIKEMBALIKAN
    ' ============================
    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        ' FITUR CARI DATA - REAL TIME SEARCH
        Try
            OpenConnection()

            Dim searchKeyword As String = TextBox1.Text.Trim()

            If String.IsNullOrEmpty(searchKeyword) Then
                Query = "SELECT p.id_peminjaman, p.kode_peminjaman, p.nama_peminjaman, 
                    b.nama_barang, p.jumlah, p.status, p.tgl_pinjam, p.tgl_kembali 
                    FROM tb_peminjaman p 
                    LEFT JOIN tb_barang b ON p.barang_id=b.id_barang
                    WHERE p.status IN ('dipinjam', 'terlambat')
                    ORDER BY p.id_peminjaman DESC"
            Else
                Query = "SELECT p.id_peminjaman, p.kode_peminjaman, p.nama_peminjaman, 
                    b.nama_barang, p.jumlah, p.status, p.tgl_pinjam, p.tgl_kembali 
                    FROM tb_peminjaman p 
                    LEFT JOIN tb_barang b ON p.barang_id=b.id_barang
                    WHERE (p.kode_peminjaman LIKE @keyword 
                       OR p.nama_peminjaman LIKE @keyword 
                       OR b.nama_barang LIKE @keyword
                       OR p.status LIKE @keyword)
                    AND p.status IN ('dipinjam', 'terlambat')
                    ORDER BY p.id_peminjaman DESC"
            End If

            Cmd = New MySqlCommand(Query, Conn)

            If Not String.IsNullOrEmpty(searchKeyword) Then
                Cmd.Parameters.AddWithValue("@keyword", "%" & searchKeyword & "%")
            End If

            Da = New MySqlDataAdapter(Cmd)
            Ds = New DataSet
            Da.Fill(Ds, "pinjam")

            DataGridView1.DataSource = Ds.Tables("pinjam")
            SetupDataGridView()
            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error saat mencari data: " & ex.Message)
            CloseConnection()
        End Try
    End Sub

    ' ============================
    ' FITUR HAPUS DATA
    ' ============================
    Private Sub PictureBox2_Click(sender As Object, e As EventArgs) Handles PictureBox2.Click
        ' FITUR HAPUS DATA
        If DataGridView1.SelectedRows.Count = 0 Then
            MessageBox.Show("Pilih data yang akan dihapus!", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim id As Integer = DataGridView1.SelectedRows(0).Cells("id_peminjaman").Value
        Dim kodePeminjaman As String = DataGridView1.SelectedRows(0).Cells("kode_peminjaman").Value.ToString()
        Dim namaPeminjam As String = DataGridView1.SelectedRows(0).Cells("nama_peminjaman").Value.ToString()
        Dim status As String = DataGridView1.SelectedRows(0).Cells("status").Value.ToString()

        ' Cek jika status masih 'dipinjam' atau 'terlambat'
        If status = "dipinjam" OrElse status = "terlambat" Then
            MessageBox.Show("Tidak dapat menghapus data peminjaman yang masih berstatus '" & status & "'!" & vbCrLf &
                       "Harap selesaikan proses pengembalian terlebih dahulu.",
                       "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show(
            $"Apakah Anda yakin ingin menghapus data peminjaman ini?" & vbCrLf & vbCrLf &
            $"Kode Peminjaman : {kodePeminjaman}" & vbCrLf &
            $"Nama Peminjam   : {namaPeminjam}" & vbCrLf &
            $"Status          : {status}",
            "Konfirmasi Hapus Data",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            HapusDataPeminjaman(id)
        End If
    End Sub

    ' METHOD UNTUK HAPUS DATA DARI DATABASE
    Private Sub HapusDataPeminjaman(id As Integer)
        Try
            OpenConnection()

            Query = "DELETE FROM tb_peminjaman WHERE id_peminjaman = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", id)

            Dim rowsAffected As Integer = Cmd.ExecuteNonQuery()

            If rowsAffected > 0 Then
                MessageBox.Show("Data peminjaman berhasil dihapus!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadDataPeminjaman() ' Refresh data setelah hapus
            Else
                MessageBox.Show("Gagal menghapus data peminjaman!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error saat menghapus data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            CloseConnection()
        End Try
    End Sub

    ' =============== REFRESH DATA + EKSPOR CSV =================
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        LoadDataPeminjaman()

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
                MessageBox.Show("Tidak ada data untuk diekspor!", "Informasi", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return False
            End If

            Using saveFileDialog As New SaveFileDialog()
                saveFileDialog.Filter = "File CSV (*.csv)|*.csv"
                saveFileDialog.Title = "Simpan Data sebagai CSV"
                saveFileDialog.FileName = $"Data_Peminjaman_{DateTime.Now:yyyyMMdd_HHmmss}.csv"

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

    ' ============================
    ' CONTEXT MENU UNTUK PENGEMBALIAN CEPAT
    ' ============================
    Private Sub DataGridView1_CellMouseClick(sender As Object, e As DataGridViewCellMouseEventArgs) Handles DataGridView1.CellMouseClick
        If e.RowIndex < 0 OrElse e.RowIndex >= DataGridView1.Rows.Count Then Return

        ' Jika klik kanan, tampilkan context menu untuk pengembalian cepat
        If e.Button = MouseButtons.Right Then
            Dim selectedRow As DataGridViewRow = DataGridView1.Rows(e.RowIndex)
            Dim status As String = selectedRow.Cells("status").Value?.ToString()

            ' Hanya tampilkan context menu untuk data yang masih dipinjam atau terlambat
            If status = "dipinjam" OrElse status = "terlambat" Then
                Dim contextMenu As New ContextMenuStrip()
                contextMenu.Items.Add("Tandai sebagai DIKEMBALIKAN", Nothing, AddressOf MarkAsReturned)

                ' Tampilkan context menu di posisi mouse
                Dim cellRectangle = DataGridView1.GetCellDisplayRectangle(e.ColumnIndex, e.RowIndex, True)
                contextMenu.Show(DataGridView1, cellRectangle.Location)
            End If
        End If
    End Sub

    Private Sub MarkAsReturned(sender As Object, e As EventArgs)
        If DataGridView1.SelectedRows.Count > 0 Then
            Dim selectedRow As DataGridViewRow = DataGridView1.SelectedRows(0)
            Dim peminjamanId As Integer = Convert.ToInt32(selectedRow.Cells("id_peminjaman").Value)

            ' Tampilkan konfirmasi
            Dim result As DialogResult = MessageBox.Show(
                $"Tandai peminjaman ini sebagai DIKEMBALIKAN?" & vbCrLf & vbCrLf &
                $"Kode: {selectedRow.Cells("kode_peminjaman").Value}" & vbCrLf &
                $"Peminjam: {selectedRow.Cells("nama_peminjaman").Value}",
                "Konfirmasi Pengembalian",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question)

            If result = DialogResult.Yes Then
                ProcessPengembalianCepat(peminjamanId, selectedRow)
            End If
        End If
    End Sub

    Private Sub ProcessPengembalianCepat(peminjamanId As Integer, selectedRow As DataGridViewRow)
        Try
            OpenConnection()

            ' Update status menjadi dikembalikan
            Query = "UPDATE tb_peminjaman SET status = 'dikembalikan' WHERE id_peminjaman = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", peminjamanId)
            Cmd.ExecuteNonQuery()

            ' Update stok barang
            Dim barangId As Integer = GetBarangIdFromPeminjaman(peminjamanId)
            Dim jumlah As Integer = Convert.ToInt32(selectedRow.Cells("jumlah").Value)

            Query = "UPDATE tb_barang 
                     SET sedang_dipinjam = sedang_dipinjam - @jumlah,
                         stok_tersedia = stok_tersedia + @jumlah
                     WHERE id_barang = @barang_id"

            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@jumlah", jumlah)
            Cmd.Parameters.AddWithValue("@barang_id", barangId)
            Cmd.ExecuteNonQuery()

            CloseConnection()

            MessageBox.Show("Data berhasil ditandai sebagai DIKEMBALIKAN dan akan hilang dari daftar!",
                          "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)

            ' Refresh data - data yang sudah dikembalikan akan hilang
            LoadDataPeminjaman()

        Catch ex As Exception
            MessageBox.Show("Error processing pengembalian: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            CloseConnection()
        End Try
    End Sub

    Private Function GetBarangIdFromPeminjaman(peminjamanId As Integer) As Integer
        Try
            Query = "SELECT barang_id FROM tb_peminjaman WHERE id_peminjaman = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", peminjamanId)

            Dim result = Cmd.ExecuteScalar()
            Return If(result IsNot Nothing, Convert.ToInt32(result), 0)
        Catch ex As Exception
            Return 0
        End Try
    End Function
End Class