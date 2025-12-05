Imports MySql.Data.MySqlClient

Public Class Form12
    ' Koneksi database
    Private connString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"
    Private Conn As MySqlConnection

    ' Variabel untuk menyimpan data peminjaman yang dipilih
    Private selectedPeminjamanId As Integer = 0
    Private selectedBarangId As Integer = 0
    Private selectedJumlah As Integer = 0
    Private selectedTglKembali As DateTime = DateTime.Now

    Private Sub Form12_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        InitializeForm()
    End Sub

    Private Sub InitializeForm()
        ' Set tanggal kembali default ke hari ini
        DateTimePicker1.Value = DateTime.Now

        ' Clear semua field
        TextBox1.Clear()
        TextBox2.Clear()
        TextBox5.Clear()

        ' Setup ComboBox denda
        ComboBox1.Items.Clear()
        ComboBox1.Items.Add("Tidak Ada Denda")
        ComboBox1.Items.Add("Denda Ringan - Rp 5.000")
        ComboBox1.Items.Add("Denda Sedang - Rp 10.000")
        ComboBox1.Items.Add("Denda Berat - Rp 25.000")
        ComboBox1.SelectedIndex = 0

        ' Generate kode pengembalian otomatis
        GenerateKodePengembalian()

        ' Reset variabel pilihan
        selectedPeminjamanId = 0
        selectedBarangId = 0
        selectedJumlah = 0
    End Sub

    Private Sub GenerateKodePengembalian()
        ' Generate kode pengembalian otomatis: KMB-timestamp
        TextBox1.Text = "KMB-" & DateTime.Now.ToString("yyyyMMddHHmmss")
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        ' Validasi kode pengembalian
        If TextBox1.Text.Length > 0 Then
            If System.Text.RegularExpressions.Regex.IsMatch(TextBox1.Text, "^KMB-[A-Za-z0-9-]+$") Then
                TextBox1.BackColor = Color.White
            Else
                TextBox1.BackColor = Color.LightPink
            End If
        Else
            TextBox1.BackColor = Color.White
        End If
    End Sub

    Private Sub TextBox2_TextChanged(sender As Object, e As EventArgs) Handles TextBox2.TextChanged
        ' Auto-cari dan validasi kode peminjaman ketika diinput
        If TextBox2.Text.Length >= 3 Then
            ValidatePeminjaman(TextBox2.Text)
        Else
            ' Reset data jika kode terlalu pendek
            selectedPeminjamanId = 0
            selectedBarangId = 0
            selectedJumlah = 0
        End If
    End Sub

    Private Sub ValidatePeminjaman(kodePeminjaman As String)
        Try
            OpenConnection()

            ' Cek apakah kode peminjaman valid dan masih aktif
            Dim query As String = "SELECT p.id_peminjaman, p.kode_peminjaman, p.name_peminjaman, 
                                  p.nisn, p.kelas, p.barang_id, p.jumlah,
                                  p.tgl_pinjam, p.tgl_kembali,
                                  b.kode_barang, b.name_barang
                           FROM tb_peminjaman p
                           JOIN tb_barang b ON p.barang_id = b.id_barang
                           WHERE p.kode_peminjaman = @kode 
                           AND p.status = 'dipinjam'"

            Dim cmd As New MySqlCommand(query, Conn)
            cmd.Parameters.AddWithValue("@kode", kodePeminjaman)

            Dim reader As MySqlDataReader = cmd.ExecuteReader()

            If reader.Read() Then
                ' Kode valid, simpan data
                selectedPeminjamanId = reader.GetInt32("id_peminjaman")
                selectedBarangId = reader.GetInt32("barang_id")
                selectedJumlah = reader.GetInt32("jumlah")
                selectedTglKembali = reader.GetDateTime("tgl_kembali")

                ' Tampilkan informasi peminjaman di keterangan
                TextBox5.Text = $"Peminjaman valid: {reader.GetString("name_peminjaman")} - {reader.GetString("name_barang")} ({selectedJumlah} unit)"
                TextBox2.BackColor = Color.LightGreen

                ' Hitung denda otomatis
                CalculateDenda()
            Else
                ' Kode tidak valid
                TextBox5.Text = "Kode peminjaman tidak ditemukan atau sudah dikembalikan"
                TextBox2.BackColor = Color.LightPink
                selectedPeminjamanId = 0
            End If

            reader.Close()
            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error validasi peminjaman: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            CloseConnection()
        End Try
    End Sub

    Private Sub DateTimePicker1_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker1.ValueChanged
        ' Validasi tanggal kembali tidak boleh lebih awal dari hari ini
        If DateTimePicker1.Value < DateTime.Now.Date Then
            MessageBox.Show("Tanggal kembali tidak boleh lebih awal dari hari ini.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            DateTimePicker1.Value = DateTime.Now.Date
        End If

        ' Hitung denda otomatis jika ada peminjaman yang valid
        If selectedPeminjamanId > 0 Then
            CalculateDenda()
        End If
    End Sub

    Private Sub TextBox5_TextChanged(sender As Object, e As EventArgs) Handles TextBox5.TextChanged
        ' Validasi panjang keterangan
        If TextBox5.Text.Length > 200 Then
            MessageBox.Show("Keterangan maksimal 200 karakter.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox5.Text = TextBox5.Text.Substring(0, 200)
            TextBox5.SelectionStart = TextBox5.Text.Length
        End If
    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ComboBox1.SelectedIndexChanged
        ' Update keterangan berdasarkan pilihan denda hanya jika belum ada keterangan terkait denda
        If selectedPeminjamanId = 0 OrElse Not TextBox5.Text.Contains("Terlambat") Then
            Select Case ComboBox1.SelectedIndex
                Case 0
                    TextBox5.Text = "Tidak ada denda - Pengembalian tepat waktu"
                Case 1
                    TextBox5.Text = "Denda ringan - Keterlambatan 1-7 hari"
                Case 2
                    TextBox5.Text = "Denda sedang - Keterlambatan 8-14 hari"
                Case 3
                    TextBox5.Text = "Denda berat - Keterlambatan >14 hari"
            End Select
        End If
    End Sub

    Private Sub CalculateDenda()
        ' Hitung denda berdasarkan selisih hari antara tgl kembali expected dan aktual
        If selectedPeminjamanId = 0 Then Return

        Try
            Dim tglKembaliAktual As DateTime = DateTimePicker1.Value
            Dim selisihHari As Integer = (tglKembaliAktual - selectedTglKembali).Days

            If selisihHari > 0 Then
                ' Terlambat
                Dim denda As Decimal = selisihHari * 5000 ' Rp 5.000 per hari

                ' Set ComboBox berdasarkan besaran denda
                If selisihHari <= 7 Then
                    ComboBox1.SelectedIndex = 1 ' Denda Ringan
                ElseIf selisihHari <= 14 Then
                    ComboBox1.SelectedIndex = 2 ' Denda Sedang
                Else
                    ComboBox1.SelectedIndex = 3 ' Denda Berat
                End If

                TextBox5.Text &= $"{vbCrLf}Terlambat {selisihHari} hari - Denda: Rp {denda:N0}"
            Else
                ' Tepat waktu
                ComboBox1.SelectedIndex = 0 ' Tidak Ada Denda
                If Not TextBox5.Text.Contains("Terlambat") Then
                    TextBox5.Text &= vbCrLf & "Tepat waktu - Tidak ada denda"
                End If
            End If

        Catch ex As Exception
            Debug.WriteLine("Error calculating denda: " & ex.Message)
        End Try
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        ' Simpan data pengembalian
        If ValidateData() Then
            SavePengembalian()
        End If
    End Sub

    Private Function ValidateData() As Boolean
        ' Validasi semua field
        If String.IsNullOrEmpty(TextBox1.Text) Then
            MessageBox.Show("Kode pengembalian harus diisi.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox1.Focus()
            Return False
        End If

        If selectedPeminjamanId = 0 Then
            MessageBox.Show("Kode peminjaman tidak valid atau sudah dikembalikan.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox2.Focus()
            Return False
        End If

        If DateTimePicker1.Value < DateTime.Now.Date Then
            MessageBox.Show("Tanggal kembali tidak valid.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            DateTimePicker1.Focus()
            Return False
        End If

        Return True
    End Function

    Private Sub SavePengembalian()
        Try
            OpenConnection()

            ' Mulai transaction
            Dim transaction As MySqlTransaction = Conn.BeginTransaction()

            Try
                ' Hitung denda berdasarkan ComboBox selection
                Dim denda As Decimal = 0
                Select Case ComboBox1.SelectedIndex
                    Case 1 : denda = 5000
                    Case 2 : denda = 10000
                    Case 3 : denda = 25000
                End Select

                ' 1. Insert data ke tb_pengembalian
                Dim insertQuery As String = "INSERT INTO tb_pengembalian 
                                          (peminjaman_id, kode_pengembalian, tgl_kembali_aktual, keterangan, denda) 
                                          VALUES (@peminjaman_id, @kode_pengembalian, @tgl_kembali_aktual, @keterangan, @denda)"

                Dim cmd As New MySqlCommand(insertQuery, Conn, transaction)
                cmd.Parameters.AddWithValue("@peminjaman_id", selectedPeminjamanId)
                cmd.Parameters.AddWithValue("@kode_pengembalian", TextBox1.Text)
                cmd.Parameters.AddWithValue("@tgl_kembali_aktual", DateTimePicker1.Value)
                cmd.Parameters.AddWithValue("@keterangan", TextBox5.Text)
                cmd.Parameters.AddWithValue("@denda", denda)

                Dim result As Integer = cmd.ExecuteNonQuery()

                If result > 0 Then
                    ' 2. Update status peminjaman menjadi 'dikembalikan'
                    Dim updatePeminjamanQuery As String = "UPDATE tb_peminjaman SET status = 'dikembalikan' WHERE id_peminjaman = @id"
                    Dim cmdUpdate As New MySqlCommand(updatePeminjamanQuery, Conn, transaction)
                    cmdUpdate.Parameters.AddWithValue("@id", selectedPeminjamanId)
                    cmdUpdate.ExecuteNonQuery()

                    ' 3. Update stok barang - kurangi sedang_dipinjam dan tambah stok_tersedia
                    Dim updateBarangQuery As String = "UPDATE tb_barang 
                                                     SET sedang_dipinjam = sedang_dipinjam - @jumlah,
                                                         stok_tersedia = stok_tersedia + @jumlah
                                                     WHERE id_barang = @barang_id"
                    Dim cmdBarang As New MySqlCommand(updateBarangQuery, Conn, transaction)
                    cmdBarang.Parameters.AddWithValue("@jumlah", selectedJumlah)
                    cmdBarang.Parameters.AddWithValue("@barang_id", selectedBarangId)
                    cmdBarang.ExecuteNonQuery()

                    ' Commit transaction
                    transaction.Commit()

                    MessageBox.Show("Data pengembalian berhasil disimpan!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Me.DialogResult = DialogResult.OK
                    Me.Close()
                Else
                    transaction.Rollback()
                    MessageBox.Show("Gagal menyimpan data pengembalian.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End If

            Catch ex As Exception
                transaction.Rollback()
                Throw ex
            End Try

            CloseConnection()

        Catch ex As Exception
            MessageBox.Show("Error saving data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            CloseConnection()
        End Try
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        ' Batal - tutup form
        Dim result As DialogResult = MessageBox.Show("Apakah Anda yakin ingin membatalkan? Semua data yang belum disimpan akan hilang.",
                                                   "Konfirmasi Batal",
                                                   MessageBoxButtons.YesNo,
                                                   MessageBoxIcon.Question)

        If result = DialogResult.Yes Then
            Me.DialogResult = DialogResult.Cancel
            Me.Close()
        End If
    End Sub

    Private Sub OpenConnection()
        If Conn Is Nothing Then
            Conn = New MySqlConnection(connString)
        End If
        If Conn.State = ConnectionState.Closed Then
            Conn.Open()
        End If
    End Sub

    Private Sub CloseConnection()
        If Conn IsNot Nothing AndAlso Conn.State = ConnectionState.Open Then
            Conn.Close()
        End If
    End Sub

    ' Event untuk improve UX
    Private Sub TextBox1_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox1.KeyPress
        If Not Char.IsLetterOrDigit(e.KeyChar) AndAlso e.KeyChar <> "-"c AndAlso e.KeyChar <> ControlChars.Back Then
            e.Handled = True
        End If
    End Sub

    Private Sub TextBox2_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox2.KeyPress
        If Not Char.IsLetterOrDigit(e.KeyChar) AndAlso e.KeyChar <> "-"c AndAlso e.KeyChar <> ControlChars.Back Then
            e.Handled = True
        End If
    End Sub

    Private Sub Form12_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        ' Pastikan koneksi ditutup
        CloseConnection()
    End Sub
End Class