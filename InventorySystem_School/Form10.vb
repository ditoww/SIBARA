Imports MySql.Data.MySqlClient
Imports System.IO

Public Class Form10
    Private currentId As Integer = 0

    ' Connection
    Private connString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"
    Private Conn As MySqlConnection
    Private Cmd As MySqlCommand
    Private Da As MySqlDataAdapter
    Private Ds As DataSet
    Private Query As String

    ' Constants untuk status
    Private Const STATUS_DIPINJAM As String = "dipinjam"
    Private Const STATUS_DIKEMBALIKAN As String = "dikembalikan"
    Private Const STATUS_TERLAMBAT As String = "terlambat"
    Private Const DENDA_PER_HARI As Decimal = 5000D

    Private WithEvents Timer1 As New Timer With {.Interval = 30000, .Enabled = True}

    Private Sub Form10_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadDataPeminjaman()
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
    ' LOAD DATA PEMINJAMAN DARI FORM7
    ' ========================================================
    Public Sub LoadDataPeminjaman(Optional searchKeyword As String = "")
        Try
            OpenConnection()

            Query = "SELECT p.id_peminjaman,
                            p.kode_peminjaman,
                            p.nama_peminjaman,
                            p.nisn,
                            p.kelas,
                            b.nama_barang,
                            p.jumlah,
                            p.tgl_pinjam,
                            p.tgl_kembali,
                            p.status,
                            CASE 
                                WHEN p.status = 'dipinjam' AND p.tgl_kembali < CURDATE() THEN 'terlambat'
                                ELSE p.status
                            END as status_display
                     FROM tb_peminjaman p
                     JOIN tb_barang b ON p.barang_id = b.id_barang"

            If Not String.IsNullOrEmpty(searchKeyword) Then
                Query &= " WHERE p.nama_peminjaman LIKE @keyword
                            OR p.kode_peminjaman LIKE @keyword
                            OR p.nisn LIKE @keyword
                            OR b.nama_barang LIKE @keyword
                            OR p.status LIKE @keyword
                            OR p.kelas LIKE @keyword"
            End If

            Query &= " ORDER BY p.tgl_pinjam DESC"

            Cmd = New MySqlCommand(Query, Conn)

            If Not String.IsNullOrEmpty(searchKeyword) Then
                Cmd.Parameters.AddWithValue("@keyword", "%" & searchKeyword & "%")
            End If

            Da = New MySqlDataAdapter(Cmd)
            Ds = New DataSet()
            Da.Fill(Ds, "peminjaman")

            DataGridView1.DataSource = Ds.Tables("peminjaman")

            ' Setup ulang DataGridView setelah data di-load
            SetupDataGridView()

            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
            CloseConnection()
        End Try
    End Sub

    Private Sub SetupDataGridView()
        DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        DataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        DataGridView1.ReadOnly = True
        DataGridView1.AllowUserToAddRows = False

        If DataGridView1.Columns.Count > 0 Then
            ' Sembunyikan kolom id
            DataGridView1.Columns("id_peminjaman").Visible = False

            ' Set header text
            DataGridView1.Columns("kode_peminjaman").HeaderText = "Kode Peminjaman"
            DataGridView1.Columns("nama_peminjaman").HeaderText = "Nama Peminjam"
            DataGridView1.Columns("nisn").HeaderText = "NISN"
            DataGridView1.Columns("kelas").HeaderText = "Kelas"
            DataGridView1.Columns("nama_barang").HeaderText = "Nama Barang"
            DataGridView1.Columns("jumlah").HeaderText = "Jumlah"
            DataGridView1.Columns("tgl_pinjam").HeaderText = "Tanggal Pinjam"
            DataGridView1.Columns("tgl_kembali").HeaderText = "Tanggal Kembali"
            DataGridView1.Columns("status").HeaderText = "Status"
            DataGridView1.Columns("status_display").HeaderText = "Status Display"

            ' Sembunyikan kolom status asli, gunakan status_display untuk tampilan
            DataGridView1.Columns("status").Visible = False

            ' Format tanggal
            DataGridView1.Columns("tgl_pinjam").DefaultCellStyle.Format = "dd/MM/yyyy"
            DataGridView1.Columns("tgl_kembali").DefaultCellStyle.Format = "dd/MM/yyyy"

            ' Terapkan warna baris berdasarkan status
            ApplyRowColors()
        End If
    End Sub

    Private Sub ApplyRowColors()
        For Each row As DataGridViewRow In DataGridView1.Rows
            If row.IsNewRow Then Continue For

            Try
                Dim statusDisplay = row.Cells("status_display").Value?.ToString()
                If statusDisplay Is Nothing Then Continue For

                Select Case statusDisplay.ToLower()
                    Case "dikembalikan"
                        row.DefaultCellStyle.BackColor = Color.LightGreen
                        row.Cells("status_display").Value = "DIKEMBALIKAN"
                    Case "terlambat"
                        row.DefaultCellStyle.BackColor = Color.Orange
                        row.Cells("status_display").Value = "TERLAMBAT"
                    Case "dipinjam"
                        row.DefaultCellStyle.BackColor = Color.LightBlue
                        row.Cells("status_display").Value = "DIPINJAM"
                End Select

            Catch ex As Exception
                Debug.WriteLine("Error processing row: " & ex.Message)
            End Try
        Next
    End Sub

    ' ========================================================
    ' FUNGSI CARI DATA - REAL TIME SEARCH
    ' ========================================================
    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        ' Fungsi cari data - real time search
        Dim searchKeyword As String = TextBox1.Text.Trim()

        ' Delay sedikit untuk menghindari search terlalu cepat (optional)
        If searchKeyword.Length >= 2 OrElse searchKeyword.Length = 0 Then
            LoadDataPeminjaman(searchKeyword)
        End If
    End Sub

    ' ========================================================
    ' PENCARIAN DENGAN ENTER
    ' ========================================================
    Private Sub TextBox1_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox1.KeyPress
        If e.KeyChar = ChrW(Keys.Enter) Then
            LoadDataPeminjaman(TextBox1.Text.Trim())
            e.Handled = True
        End If
    End Sub

    ' ========================================================
    ' KLIK DATA UNTUK PENGEMBALIAN
    ' ========================================================
    Private Sub DataGridView1_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellDoubleClick
        If e.RowIndex < 0 OrElse e.RowIndex >= DataGridView1.Rows.Count Then Return

        Dim selectedRow As DataGridViewRow = DataGridView1.Rows(e.RowIndex)

        ' Ambil data dari row yang diklik
        Dim peminjamanId As Integer = Convert.ToInt32(selectedRow.Cells("id_peminjaman").Value)
        Dim kodePeminjaman As String = selectedRow.Cells("kode_peminjaman").Value.ToString()
        Dim status = selectedRow.Cells("status").Value?.ToString()

        If status Is Nothing Then Return

        ' Cek jika status sudah dikembalikan
        If status = STATUS_DIKEMBALIKAN Then
            MessageBox.Show("Peminjaman ini sudah dikembalikan.", "Informasi", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        ' Tampilkan dialog konfirmasi pengembalian
        Dim result As DialogResult = MessageBox.Show(
            $"Apakah Anda ingin melakukan pengembalian untuk peminjaman ini?" & vbCrLf & vbCrLf &
            $"Kode Peminjaman: {kodePeminjaman}" & vbCrLf &
            $"Nama Peminjam: {selectedRow.Cells("nama_peminjaman").Value}" & vbCrLf &
            $"Barang: {selectedRow.Cells("nama_barang").Value}" & vbCrLf &
            $"Jumlah: {selectedRow.Cells("jumlah").Value}",
            "Konfirmasi Pengembalian",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            ProcessPengembalian(peminjamanId, selectedRow)
        End If
    End Sub

    Private Sub ProcessPengembalian(peminjamanId As Integer, selectedRow As DataGridViewRow)
        Try
            OpenConnection()

            ' Hitung denda jika terlambat
            Dim tglKembali As DateTime = Convert.ToDateTime(selectedRow.Cells("tgl_kembali").Value)
            Dim tglKembaliAktual As DateTime = DateTime.Now
            Dim selisihHari As Integer = (tglKembaliAktual - tglKembali).Days
            Dim denda As Decimal = 0

            If selisihHari > 0 Then
                denda = selisihHari * DENDA_PER_HARI
            End If

            ' Tentukan status baru
            Dim statusBaru As String = If(selisihHari > 0, STATUS_TERLAMBAT, STATUS_DIKEMBALIKAN)

            ' Mulai transaction untuk konsistensi data
            Dim transaction As MySqlTransaction = Conn.BeginTransaction()

            Try
                ' 1. Update status di tb_peminjaman
                Query = "UPDATE tb_peminjaman SET status = @status WHERE id_peminjaman = @id"
                Cmd = New MySqlCommand(Query, Conn, transaction)
                Cmd.Parameters.AddWithValue("@status", statusBaru)
                Cmd.Parameters.AddWithValue("@id", peminjamanId)
                Cmd.ExecuteNonQuery()

                ' 2. Insert ke tb_pengembalian - SESUAIKAN DENGAN STRUKTUR TABEL
                ' Cek dulu apakah tabel tb_pengembalian sudah ada
                If CheckTableExists("tb_pengembalian") Then
                    ' Jika tabel ada, gunakan struktur yang sesuai
                    If CheckColumnExists("tb_pengembalian", "kode_pengembalian") Then
                        ' Jika ada kolom kode_pengembalian
                        Dim kodePengembalian As String = "KMB-" & DateTime.Now.ToString("yyyyMMddHHmmss")
                        Query = "INSERT INTO tb_pengembalian (peminjaman_id, kode_pengembalian, tgl_kembali_aktual, keterangan, denda) 
                                 VALUES (@peminjaman_id, @kode_pengembalian, @tgl_kembali_aktual, @keterangan, @denda)"
                        Cmd = New MySqlCommand(Query, Conn, transaction)
                        Cmd.Parameters.AddWithValue("@kode_pengembalian", kodePengembalian)
                    Else
                        ' Jika tidak ada kolom kode_pengembalian
                        Query = "INSERT INTO tb_pengembalian (peminjaman_id, tgl_kembali_aktual, keterangan, denda) 
                                 VALUES (@peminjaman_id, @tgl_kembali_aktual, @keterangan, @denda)"
                        Cmd = New MySqlCommand(Query, Conn, transaction)
                    End If

                    Cmd.Parameters.AddWithValue("@peminjaman_id", peminjamanId)
                    Cmd.Parameters.AddWithValue("@tgl_kembali_aktual", tglKembaliAktual)
                    Cmd.Parameters.AddWithValue("@keterangan", $"Pengembalian {If(selisihHari > 0, "terlambat " & selisihHari & " hari", "tepat waktu")}")
                    Cmd.Parameters.AddWithValue("@denda", denda)
                    Cmd.ExecuteNonQuery()
                Else
                    ' Jika tabel tidak ada, buat tabel terlebih dahulu
                    CreatePengembalianTable(transaction)

                    ' Insert data setelah tabel dibuat
                    Query = "INSERT INTO tb_pengembalian (peminjaman_id, tgl_kembali_aktual, keterangan, denda) 
                             VALUES (@peminjaman_id, @tgl_kembali_aktual, @keterangan, @denda)"
                    Cmd = New MySqlCommand(Query, Conn, transaction)
                    Cmd.Parameters.AddWithValue("@peminjaman_id", peminjamanId)
                    Cmd.Parameters.AddWithValue("@tgl_kembali_aktual", tglKembaliAktual)
                    Cmd.Parameters.AddWithValue("@keterangan", $"Pengembalian {If(selisihHari > 0, "terlambat " & selisihHari & " hari", "tepat waktu")}")
                    Cmd.Parameters.AddWithValue("@denda", denda)
                    Cmd.ExecuteNonQuery()
                End If

                ' 3. Update stok barang
                Dim barangId As Integer = GetBarangIdFromPeminjaman(peminjamanId)
                Dim jumlah As Integer = Convert.ToInt32(selectedRow.Cells("jumlah").Value)

                Query = "UPDATE tb_barang 
                         SET sedang_dipinjam = sedang_dipinjam - @jumlah,
                             stok_tersedia = stok_tersedia + @jumlah
                         WHERE id_barang = @barang_id"

                Cmd = New MySqlCommand(Query, Conn, transaction)
                Cmd.Parameters.AddWithValue("@jumlah", jumlah)
                Cmd.Parameters.AddWithValue("@barang_id", barangId)
                Cmd.ExecuteNonQuery()

                ' Commit transaction
                transaction.Commit()

                CloseConnection()

                MessageBox.Show($"Pengembalian berhasil!" & vbCrLf &
                              If(denda > 0, $"Denda: Rp {denda:N0}", "Tidak ada denda"),
                              "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)

                ' Refresh data
                LoadDataPeminjaman()
                SafeRefreshMainDashboard()

            Catch ex As Exception
                ' Rollback transaction jika ada error
                transaction.Rollback()
                Throw ex
            End Try

        Catch ex As Exception
            MessageBox.Show("Error processing pengembalian: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            CloseConnection()
        End Try
    End Sub

    ' Method untuk cek apakah tabel exists
    Private Function CheckTableExists(tableName As String) As Boolean
        Try
            Query = $"SELECT COUNT(*) FROM information_schema.tables 
                     WHERE table_schema = 'sistem_inventaris_sekolah' 
                     AND table_name = '{tableName}'"
            Cmd = New MySqlCommand(Query, Conn)
            Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())
            Return count > 0
        Catch
            Return False
        End Try
    End Function

    ' Method untuk cek apakah kolom exists
    Private Function CheckColumnExists(tableName As String, columnName As String) As Boolean
        Try
            Query = $"SELECT COUNT(*) FROM information_schema.columns 
                     WHERE table_schema = 'sistem_inventaris_sekolah' 
                     AND table_name = '{tableName}' 
                     AND column_name = '{columnName}'"
            Cmd = New MySqlCommand(Query, Conn)
            Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())
            Return count > 0
        Catch
            Return False
        End Try
    End Function

    ' Method untuk buat tabel pengembalian jika tidak ada
    Private Sub CreatePengembalianTable(transaction As MySqlTransaction)
        Query = "CREATE TABLE IF NOT EXISTS tb_pengembalian (
                    id_pengembalian INT PRIMARY KEY AUTO_INCREMENT,
                    peminjaman_id INT NOT NULL,
                    tgl_kembali_aktual DATE NOT NULL,
                    keterangan TEXT,
                    denda DECIMAL(15,2) DEFAULT 0,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (peminjaman_id) REFERENCES tb_peminjaman(id_peminjaman)
                )"
        Cmd = New MySqlCommand(Query, Conn, transaction)
        Cmd.ExecuteNonQuery()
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

    ' ========================================================
    ' PENCARIAN DENGAN KLIK ICON
    ' ========================================================
    Private Sub PictureBox3_Click(sender As Object, e As EventArgs) Handles PictureBox3.Click
        LoadDataPeminjaman(TextBox1.Text.Trim())
    End Sub

    Private Sub DataGridView1_SelectionChanged(sender As Object, e As EventArgs) Handles DataGridView1.SelectionChanged
        If DataGridView1.SelectedRows.Count > 0 Then
            Dim row = DataGridView1.SelectedRows(0)
            If row.Cells("id_peminjaman").Value IsNot Nothing Then
                Integer.TryParse(row.Cells("id_peminjaman").Value.ToString(), currentId)
            End If
        End If
    End Sub

    ' ========================================================
    ' EXPORT CSV
    ' ========================================================
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        If ExportToCSVWithDialog() Then
            MessageBox.Show("Data berhasil diekspor ke CSV!")
        Else
            MessageBox.Show("Gagal mengekspor data ke CSV!")
        End If
    End Sub

    Private Function ExportToCSVWithDialog() As Boolean
        Try
            If DataGridView1.Rows.Count = 0 Then
                MessageBox.Show("Tidak ada data untuk diekspor!")
                Return False
            End If

            Using saveFileDialog As New SaveFileDialog()
                saveFileDialog.Filter = "File CSV (*.csv)|*.csv"
                saveFileDialog.Title = "Simpan Data Pengembalian sebagai CSV"
                saveFileDialog.FileName = $"Data_Pengembalian_{DateTime.Now:yyyyMMdd_HHmmss}.csv"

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

    ' ========================================================
    ' TIMER UNTUK UPDATE STATUS TERLAMBAT
    ' ========================================================
    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Try
            OpenConnection()

            ' Update status menjadi terlambat untuk peminjaman yang melewati tanggal kembali
            Query = "UPDATE tb_peminjaman 
                     SET status = @status_terlambat
                     WHERE tgl_kembali < CURDATE() 
                     AND status = @status_dipinjam"

            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@status_terlambat", STATUS_TERLAMBAT)
            Cmd.Parameters.AddWithValue("@status_dipinjam", STATUS_DIPINJAM)
            Cmd.ExecuteNonQuery()

            CloseConnection()

            ' Refresh data jika ada perubahan
            LoadDataPeminjaman(TextBox1.Text.Trim())
            SafeRefreshMainDashboard()

        Catch ex As Exception
            Try
                CloseConnection()
            Catch
            End Try
            Debug.WriteLine("Timer tick error: " & ex.Message)
        End Try
    End Sub

    ' ========================================================
    ' REFRESH MAIN DASHBOARD
    ' ========================================================
    Private Sub SafeRefreshMainDashboard()
        Try
            Dim frm = Application.OpenForms("Form3")
            If frm IsNot Nothing Then
                ' Panggil method refresh dashboard jika ada
            End If
        Catch
        End Try
    End Sub

    ' ========================================================
    ' Context Menu untuk perubahan status cepat
    ' ========================================================
    Private Sub DataGridView1_CellMouseClick(sender As Object, e As DataGridViewCellMouseEventArgs) Handles DataGridView1.CellMouseClick
        If e.RowIndex < 0 OrElse e.RowIndex >= DataGridView1.Rows.Count Then Return

        ' Jika klik kanan, tampilkan context menu
        If e.Button = MouseButtons.Right Then
            Dim selectedRow As DataGridViewRow = DataGridView1.Rows(e.RowIndex)
            Dim status = selectedRow.Cells("status").Value?.ToString()

            If status Is Nothing Then Return

            If status = STATUS_DIPINJAM Then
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
            ProcessPengembalian(peminjamanId, selectedRow)
        End If
    End Sub

    ' Clean up resources
    Private Sub Form10_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        Timer1.Enabled = False
        Timer1.Dispose()
        CloseConnection()
    End Sub

End Class