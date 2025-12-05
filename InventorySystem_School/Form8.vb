Imports MySql.Data.MySqlClient

Public Class Form8
    Public Property Mode As String = "Tambah" ' "Tambah" atau "Edit"
    Public Property PeminjamanId As Integer = 0

    Private originalBarangId As Integer = 0
    Private originalJumlah As Integer = 0

    Private Sub Form8_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadComboBoxBarang()

        If Mode = "Edit" AndAlso PeminjamanId > 0 Then
            LoadDataPeminjaman()
            Text = "Edit Peminjaman"
        Else
            Text = "Tambah Peminjaman"
            GenerateKodePeminjaman()
            DateTimePicker1.Value = DateTime.Now
            DateTimePicker2.Value = DateTime.Now.AddDays(3)
            TextBox6.Text = "dipinjam" ' Status default
        End If
    End Sub

    Private Sub LoadComboBoxBarang()
        Try
            OpenConnection()
            Query = "SELECT id_barang, kode_barang, nama_barang, stok_tersedia FROM tb_barang WHERE stok_tersedia > 0 ORDER BY nama_barang"
            Cmd = New MySqlCommand(Query, Conn)
            Rd = Cmd.ExecuteReader()

            ComboBox1.Items.Clear()
            While Rd.Read()
                ' Tambahkan item ComboBox: tampilkan kode dan nama barang, value adalah id_barang
                ComboBox1.Items.Add(New ComboBoxItem(Rd("kode_barang") & " - " & Rd("nama_barang") & " (Tersedia: " & Rd("stok_tersedia") & ")", Rd("id_barang")))
            End While
            Rd.Close()
            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error loading data barang: " & ex.Message)
        End Try
    End Sub

    Private Sub GenerateKodePeminjaman()
        Try
            OpenConnection()
            Query = "SELECT COUNT(*) as total FROM tb_peminjaman"
            Cmd = New MySqlCommand(Query, Conn)
            Rd = Cmd.ExecuteReader()

            If Rd.Read() Then
                Dim totalPeminjaman As Integer = Rd("total") + 1
                TextBox1.Text = "PJN-" & totalPeminjaman.ToString("D3")
            End If
            Rd.Close()
            CloseConnection()
        Catch ex As Exception
            ' Fallback kode
            TextBox1.Text = "PJN-001"
        End Try
    End Sub

    Private Sub LoadDataPeminjaman()
        Try
            OpenConnection()
            Query = "SELECT * FROM tb_peminjaman WHERE id_peminjaman = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", PeminjamanId)
            Rd = Cmd.ExecuteReader()

            If Rd.Read() Then
                TextBox1.Text = Rd("kode_peminjaman").ToString()
                TextBox2.Text = Rd("nama_peminjaman").ToString()
                TextBox3.Text = Rd("nisn").ToString()
                TextBox5.Text = Rd("kelas").ToString()
                TextBox4.Text = Rd("jumlah").ToString()
                TextBox6.Text = Rd("status").ToString()
                DateTimePicker1.Value = Convert.ToDateTime(Rd("tgl_pinjam"))
                DateTimePicker2.Value = Convert.ToDateTime(Rd("tgl_kembali"))

                originalBarangId = Rd("barang_id")
                originalJumlah = Rd("jumlah")

                ' Load data barang yang dipinjam
                Dim barangId As Integer = Rd("barang_id")
                Rd.Close()

                ' Cari barang di ComboBox
                For Each item As ComboBoxItem In ComboBox1.Items
                    If item.Value = barangId Then
                        ComboBox1.SelectedItem = item
                        Exit For
                    End If
                Next

            Else
                Rd.Close()
            End If

            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        'textbox untuk kode peminjman (otomatis terisi ketika menambahkan data peminjaman)'
    End Sub

    Private Sub Label6_Click(sender As Object, e As EventArgs) Handles Label6.Click
        'kode peminjman'
    End Sub

    Private Sub Label1_Click(sender As Object, e As EventArgs) Handles Label1.Click
        'nama peminjman
    End Sub

    Private Sub TextBox2_TextChanged(sender As Object, e As EventArgs) Handles TextBox2.TextChanged
        'textbox nama peminjaman 
    End Sub

    Private Sub TextBox3_TextChanged(sender As Object, e As EventArgs) Handles TextBox3.TextChanged
        'textbox untuk NISN'
    End Sub

    Private Sub TextBox5_TextChanged(sender As Object, e As EventArgs) Handles TextBox5.TextChanged
        'textbox untuk kelas siswa'
    End Sub

    Private Sub TextBox8_TextChanged(sender As Object, e As EventArgs) Handles TextBox8.TextChanged
        'textbox untuk nama barang, nanti ketika kode barang sudah ditentukan nama barang otomatis terisi karena berdasarkan inputan data barang di tabel form5.vb'
    End Sub

    Private Sub TextBox4_TextChanged(sender As Object, e As EventArgs) Handles TextBox4.TextChanged
        'textbox untuk jumlah barang yang dipinjam'
    End Sub

    Private Sub TextBox6_TextChanged(sender As Object, e As EventArgs) Handles TextBox6.TextChanged
        'status barang nanti otomatis terisi dipinjam setiap ingin meng input, tapi Setelah lewat tanggal kembali → berubah menjadi "Terlambat"
        'Jika sudah dikembalikan → "Tersedia"'
    End Sub

    Private Sub DateTimePicker1_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker1.ValueChanged
        'tanggal pnjam 
    End Sub

    Private Sub DateTimePicker2_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker2.ValueChanged
        'tanggal kembali aturannya maksimal 3 hari kalau lewat dari 3 hari maka status otomatis menjadi terlambat
        ' Validasi maksimal 3 hari
        If (DateTimePicker2.Value - DateTimePicker1.Value).TotalDays > 3 Then
            MessageBox.Show("Maksimal peminjaman adalah 3 hari!", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            DateTimePicker2.Value = DateTimePicker1.Value.AddDays(3)
        End If
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        'button simpan, ketika di klik data yang sudah diinput akan tampil di tabel '
        If ValidateInput() Then
            If Mode = "Tambah" Then
                SimpanPeminjamanBaru()
            Else
                UpdatePeminjaman()
            End If
        End If
    End Sub

    Private Function ValidateInput() As Boolean
        If String.IsNullOrWhiteSpace(TextBox1.Text) Then
            MessageBox.Show("Kode peminjaman harus diisi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox1.Focus()
            Return False
        End If

        If String.IsNullOrWhiteSpace(TextBox2.Text) Then
            MessageBox.Show("Nama peminjam harus diisi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox2.Focus()
            Return False
        End If

        If ComboBox1.SelectedIndex = -1 Then
            MessageBox.Show("Kode barang harus dipilih!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            ComboBox1.Focus()
            Return False
        End If

        If String.IsNullOrWhiteSpace(TextBox4.Text) OrElse Not IsNumeric(TextBox4.Text) Then
            MessageBox.Show("Jumlah harus diisi dengan angka!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox4.Focus()
            Return False
        End If

        ' Cek stok tersedia
        Dim selectedBarangId As Integer = DirectCast(ComboBox1.SelectedItem, ComboBoxItem).Value
        Dim jumlah As Integer = Integer.Parse(TextBox4.Text)

        If Mode = "Tambah" Then
            If Not CekStokTersedia(selectedBarangId, jumlah) Then
                MessageBox.Show("Stok tidak mencukupi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If
        Else
            ' Jika edit, perhatikan perubahan jumlah
            If selectedBarangId = originalBarangId Then
                If jumlah > originalJumlah Then
                    Dim tambahan As Integer = jumlah - originalJumlah
                    If Not CekStokTersedia(selectedBarangId, tambahan) Then
                        MessageBox.Show("Stok tidak mencukupi untuk menambah jumlah!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return False
                    End If
                End If
            Else
                ' Jika ganti barang, cek stok barang baru
                If Not CekStokTersedia(selectedBarangId, jumlah) Then
                    MessageBox.Show("Stok barang yang dipilih tidak mencukupi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return False
                End If
            End If
        End If

        Return True
    End Function

    Private Function CekStokTersedia(barangId As Integer, jumlah As Integer) As Boolean
        Try
            OpenConnection()
            Query = "SELECT stok_tersedia FROM tb_barang WHERE id_barang = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", barangId)
            Dim stokTersedia As Integer = Convert.ToInt32(Cmd.ExecuteScalar())

            CloseConnection()

            Return (stokTersedia >= jumlah)
        Catch ex As Exception
            Return False
        End Try
    End Function

    Private Sub SimpanPeminjamanBaru()
        Try
            OpenConnection()

            ' Cek kode peminjaman sudah ada
            Query = "SELECT COUNT(*) FROM tb_peminjaman WHERE kode_peminjaman = @kode"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
            Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())

            If count > 0 Then
                MessageBox.Show("Kode peminjaman sudah digunakan!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            ' Insert baru
            Query = "INSERT INTO tb_peminjaman (kode_peminjaman, nama_peminjaman, nisn, kelas, barang_id, jumlah, status, tgl_pinjam, tgl_kembali) " &
                    "VALUES (@kode, @nama, @nisn, @kelas, @barang_id, @jumlah, @status, @tgl_pinjam, @tgl_kembali)"

            Cmd = New MySqlCommand(Query, Conn)
            AddParameters(Cmd)

            Dim result As Integer = Cmd.ExecuteNonQuery()

            If result > 0 Then
                ' Update stok barang: kurangi stok_tersedia, tambah sedang_dipinjam
                Dim barangId As Integer = DirectCast(ComboBox1.SelectedItem, ComboBoxItem).Value
                Dim jumlah As Integer = Integer.Parse(TextBox4.Text)

                Query = "UPDATE tb_barang SET stok_tersedia = stok_tersedia - @jumlah, sedang_dipinjam = sedang_dipinjam + @jumlah WHERE id_barang = @barang_id"
                Cmd = New MySqlCommand(Query, Conn)
                Cmd.Parameters.AddWithValue("@jumlah", jumlah)
                Cmd.Parameters.AddWithValue("@barang_id", barangId)
                Cmd.ExecuteNonQuery()

                MessageBox.Show("Peminjaman berhasil disimpan!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            Else
                MessageBox.Show("Gagal menyimpan peminjaman!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error menyimpan data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdatePeminjaman()
        Try
            OpenConnection()

            ' Cek kode peminjaman sudah digunakan oleh peminjaman lain
            Query = "SELECT COUNT(*) FROM tb_peminjaman WHERE kode_peminjaman = @kode AND id_peminjaman != @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
            Cmd.Parameters.AddWithValue("@id", PeminjamanId)
            Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())

            If count > 0 Then
                MessageBox.Show("Kode peminjaman sudah digunakan!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            ' Update data peminjaman
            Query = "UPDATE tb_peminjaman SET kode_peminjaman = @kode, nama_peminjaman = @nama, nisn = @nisn, kelas = @kelas, " &
                    "barang_id = @barang_id, jumlah = @jumlah, status = @status, tgl_pinjam = @tgl_pinjam, tgl_kembali = @tgl_kembali " &
                    "WHERE id_peminjaman = @id"

            Cmd = New MySqlCommand(Query, Conn)
            AddParameters(Cmd)
            Cmd.Parameters.AddWithValue("@id", PeminjamanId)

            Dim result As Integer = Cmd.ExecuteNonQuery()

            If result > 0 Then
                ' Update stok barang
                Dim newBarangId As Integer = DirectCast(ComboBox1.SelectedItem, ComboBoxItem).Value
                Dim newJumlah As Integer = Integer.Parse(TextBox4.Text)

                ' Jika barang berubah atau jumlah berubah, update stok
                If originalBarangId <> newBarangId OrElse originalJumlah <> newJumlah Then
                    ' Kembalikan stok barang lama
                    Query = "UPDATE tb_barang SET stok_tersedia = stok_tersedia + @jumlah, sedang_dipinjam = sedang_dipinjam - @jumlah WHERE id_barang = @barang_id"
                    Cmd = New MySqlCommand(Query, Conn)
                    Cmd.Parameters.AddWithValue("@jumlah", originalJumlah)
                    Cmd.Parameters.AddWithValue("@barang_id", originalBarangId)
                    Cmd.ExecuteNonQuery()

                    ' Kurangi stok barang baru
                    Query = "UPDATE tb_barang SET stok_tersedia = stok_tersedia - @jumlah, sedang_dipinjam = sedang_dipinjam + @jumlah WHERE id_barang = @barang_id"
                    Cmd = New MySqlCommand(Query, Conn)
                    Cmd.Parameters.AddWithValue("@jumlah", newJumlah)
                    Cmd.Parameters.AddWithValue("@barang_id", newBarangId)
                    Cmd.ExecuteNonQuery()
                ElseIf originalJumlah <> newJumlah Then
                    ' Jika hanya jumlah yang berubah dan barang sama
                    Dim selisih As Integer = newJumlah - originalJumlah
                    If selisih > 0 Then
                        ' Jika jumlah bertambah, kurangi stok
                        Query = "UPDATE tb_barang SET stok_tersedia = stok_tersedia - @selisih, sedang_dipinjam = sedang_dipinjam + @selisih WHERE id_barang = @barang_id"
                    Else
                        ' Jika jumlah berkurang, tambah stok
                        Query = "UPDATE tb_barang SET stok_tersedia = stok_tersedia + @selisih, sedang_dipinjam = sedang_dipinjam - @selisih WHERE id_barang = @barang_id"
                    End If
                    Cmd = New MySqlCommand(Query, Conn)
                    Cmd.Parameters.AddWithValue("@selisih", Math.Abs(selisih))
                    Cmd.Parameters.AddWithValue("@barang_id", newBarangId)
                    Cmd.ExecuteNonQuery()
                End If

                MessageBox.Show("Peminjaman berhasil diupdate!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            Else
                MessageBox.Show("Gagal mengupdate peminjaman!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error mengupdate data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub AddParameters(cmd As MySqlCommand)
        cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
        cmd.Parameters.AddWithValue("@nama", TextBox2.Text)
        cmd.Parameters.AddWithValue("@nisn", TextBox3.Text)
        cmd.Parameters.AddWithValue("@kelas", TextBox5.Text)
        cmd.Parameters.AddWithValue("@barang_id", DirectCast(ComboBox1.SelectedItem, ComboBoxItem).Value)
        cmd.Parameters.AddWithValue("@jumlah", Integer.Parse(TextBox4.Text))
        cmd.Parameters.AddWithValue("@status", TextBox6.Text)
        cmd.Parameters.AddWithValue("@tgl_pinjam", DateTimePicker1.Value.Date)
        cmd.Parameters.AddWithValue("@tgl_kembali", DateTimePicker2.Value.Date)
    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ComboBox1.SelectedIndexChanged
        'kode barang, nanti bisa di dropdown yang isinya sama dengan kode barang yang sudah dinnput di tabel yang ada di form5 (data barang)
        If ComboBox1.SelectedItem IsNot Nothing Then
            Dim selectedItem As ComboBoxItem = DirectCast(ComboBox1.SelectedItem, ComboBoxItem)
            ' Kita bisa mengambil nama barang dari text yang ditampilkan, atau query lagi
            ' Untuk sederhana, kita ambil dari text yang ditampilkan (format: "KODE - NAMA (Tersedia: X)")
            Dim displayText As String = selectedItem.Text
            ' Ambil nama barang (dari tengah sampai sebelum tanda kurung)
            Dim namaBarang As String = displayText.Split(New String() {" - "}, StringSplitOptions.None)(1)
            If namaBarang.Contains("(") Then
                namaBarang = namaBarang.Substring(0, namaBarang.IndexOf("(")).Trim()
            End If
            TextBox8.Text = namaBarang
        End If
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        'button batal untuk cancel'
        Me.DialogResult = DialogResult.Cancel
        Me.Close()
    End Sub

    ' Validasi input angka saja untuk field numeric
    Private Sub NumericTextBox_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox4.KeyPress
        If Not Char.IsDigit(e.KeyChar) AndAlso Not Char.IsControl(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub
End Class

' Class untuk ComboBox item yang menyimpan value (id_barang) dan text untuk display
Public Class ComboBoxItem
    Public Property Text As String
    Public Property Value As Integer

    Public Sub New(text As String, value As Integer)
        Me.Text = text
        Me.Value = value
    End Sub

    Public Overrides Function ToString() As String
        Return Text
    End Function
End Class