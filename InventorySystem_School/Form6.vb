Imports MySql.Data.MySqlClient
Imports System.IO

Public Class Form6
    Public Property Mode As String = "Tambah" ' "Tambah" atau "Edit"
    Public Property BarangId As Integer = 0

    Private imageBytes As Byte() = Nothing
    Private originalKodeBarang As String = ""

    ' Daftar kategori (tampil di combobox)
    Private kategoriList As String() = {
        "Peralatan Elektronik",
        "Peralatan Laboratorium",
        "Perangkat Jaringan",
        "Buku dan Media Pembelajaran",
        "Perabot"
    }

    Private Sub Form6_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadKategori()

        If Mode = "Edit" AndAlso BarangId > 0 Then
            LoadDataBarang()
            Text = "Edit Barang"
        Else
            Text = "Tambah Barang"
            GenerateKodeBarang()
        End If
    End Sub

    Private Sub LoadKategori()
        ComboBox1.Items.Clear()
        For Each kategori As String In kategoriList
            ComboBox1.Items.Add(kategori)
        Next
    End Sub

    Private Sub GenerateKodeBarang()
        Try
            OpenConnection()
            Query = "SELECT COUNT(*) as total FROM tb_barang"
            Cmd = New MySqlCommand(Query, Conn)
            Dim totalObj = Cmd.ExecuteScalar()
            Dim totalBarang As Integer = 0
            If totalObj IsNot Nothing AndAlso Integer.TryParse(totalObj.ToString(), totalBarang) Then
                totalBarang = totalBarang + 1
            Else
                totalBarang = 1
            End If
            TextBox1.Text = "BRG" & totalBarang.ToString("D3")
            CloseConnection()
        Catch ex As Exception
            ' Fallback kode
            TextBox1.Text = "BRG001"
        End Try
    End Sub

    Private Sub LoadDataBarang()
        Try
            OpenConnection()
            Query = "SELECT * FROM tb_barang WHERE id_barang = @id"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@id", BarangId)
            Rd = Cmd.ExecuteReader()

            If Rd.Read() Then
                TextBox1.Text = Rd("kode_barang").ToString()
                originalKodeBarang = TextBox1.Text
                TextBox2.Text = Rd("nama_barang").ToString()

                ' Set kategori (db menyimpan int id)
                Dim kategoriId As Integer = 0
                If Not Rd.IsDBNull(Rd.GetOrdinal("kategori")) Then
                    Integer.TryParse(Rd("kategori").ToString(), kategoriId)
                    Dim kategoriName = GetKategoriName(kategoriId)
                    If kategoriName IsNot Nothing AndAlso ComboBox1.Items.Contains(kategoriName) Then
                        ComboBox1.SelectedItem = kategoriName
                    End If
                End If

                TextBox4.Text = Rd("stok").ToString()
                TextBox5.Text = Rd("sedang_dipinjam").ToString()
                TextBox6.Text = Rd("stok_tersedia").ToString()
                TextBox7.Text = Rd("rusak").ToString()
                TextBox8.Text = Rd("deskripsi").ToString()

                ' Load gambar
                If Not Rd.IsDBNull(Rd.GetOrdinal("gambar")) Then
                    imageBytes = DirectCast(Rd("gambar"), Byte())
                    Using ms As New MemoryStream(imageBytes)
                        PictureBox1.Image = Image.FromStream(ms)
                    End Using
                Else
                    imageBytes = Nothing
                    PictureBox1.Image = Nothing
                End If
            End If
            Rd.Close()
            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        ' textbox kode
    End Sub

    Private Sub TextBox2_TextChanged(sender As Object, e As EventArgs) Handles TextBox2.TextChanged
        ' textbox nama barang
    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ComboBox1.SelectedIndexChanged
        ' combobox kategori
    End Sub

    Private Sub TextBox4_TextChanged(sender As Object, e As EventArgs) Handles TextBox4.TextChanged
        CalculateStokTersedia()
    End Sub

    Private Sub TextBox5_TextChanged(sender As Object, e As EventArgs) Handles TextBox5.TextChanged
        CalculateStokTersedia()
    End Sub

    Private Sub TextBox6_TextChanged(sender As Object, e As EventArgs) Handles TextBox6.TextChanged
        ' stok tersedia (otomatis)
    End Sub

    Private Sub TextBox7_TextChanged(sender As Object, e As EventArgs) Handles TextBox7.TextChanged
        CalculateStokTersedia()
    End Sub

    Private Sub TextBox8_TextChanged(sender As Object, e As EventArgs) Handles TextBox8.TextChanged
        ' deskripsi
    End Sub

    Private Sub CalculateStokTersedia()
        Try
            Dim stokTotal As Integer = 0
            Dim sedangDipinjam As Integer = 0
            Dim rusak As Integer = 0

            Integer.TryParse(TextBox4.Text, stokTotal)
            Integer.TryParse(TextBox5.Text, sedangDipinjam)
            Integer.TryParse(TextBox7.Text, rusak)

            Dim stokTersedia As Integer = stokTotal - sedangDipinjam - rusak
            If stokTersedia < 0 Then stokTersedia = 0
            TextBox6.Text = stokTersedia.ToString()
        Catch ex As Exception
            TextBox6.Text = "0"
        End Try
    End Sub

    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click
        ' klik picturebox
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        ' upload gambar
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Filter = "Image Files|*.jpg;*.jpeg;*.png;*.gif;*.bmp"
        openFileDialog.Title = "Pilih Gambar Barang"

        If openFileDialog.ShowDialog() = DialogResult.OK Then
            Try
                ' Load image to picturebox
                Dim img = Image.FromFile(openFileDialog.FileName)
                PictureBox1.Image = img

                ' Convert image to byte array
                Using ms As New MemoryStream()
                    img.Save(ms, img.RawFormat)
                    imageBytes = ms.ToArray()
                End Using
            Catch ex As Exception
                MessageBox.Show("Error loading image: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        ' Simpan
        If ValidateInput() Then
            If Mode = "Tambah" Then
                SimpanBarangBaru()
            Else
                UpdateBarang()
            End If
        End If
    End Sub

    Private Function ValidateInput() As Boolean
        If String.IsNullOrWhiteSpace(TextBox1.Text) Then
            MessageBox.Show("Kode barang harus diisi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox1.Focus()
            Return False
        End If

        If String.IsNullOrWhiteSpace(TextBox2.Text) Then
            MessageBox.Show("Nama barang harus diisi!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox2.Focus()
            Return False
        End If

        If ComboBox1.SelectedIndex = -1 Then
            MessageBox.Show("Kategori harus dipilih!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            ComboBox1.Focus()
            Return False
        End If

        ' validasi numeric fields
        Dim n As Integer
        If Not Integer.TryParse(TextBox4.Text, n) Then
            MessageBox.Show("Stok harus angka!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox4.Focus()
            Return False
        End If
        If Not Integer.TryParse(TextBox5.Text, n) Then
            MessageBox.Show("Sedang dipinjam harus angka!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox5.Focus()
            Return False
        End If
        If Not Integer.TryParse(TextBox7.Text, n) Then
            MessageBox.Show("Rusak harus angka!", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            TextBox7.Focus()
            Return False
        End If

        Return True
    End Function

    Private Sub SimpanBarangBaru()
        Try
            OpenConnection()

            ' Cek kode barang sudah ada
            Query = "SELECT COUNT(*) FROM tb_barang WHERE kode_barang = @kode"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
            Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())

            If count > 0 Then
                MessageBox.Show("Kode barang sudah digunakan!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                CloseConnection()
                Return
            End If

            ' Insert baru (pastikan parameter sesuai: @stok)
            Query = "INSERT INTO tb_barang (kode_barang, nama_barang, kategori, stok, sedang_dipinjam, stok_tersedia, rusak, deskripsi, gambar) " &
                    "VALUES (@kode, @nama, @kategori, @stok, @sedang_dipinjam, @stok_tersedia, @rusak, @deskripsi, @gambar)"
            Cmd = New MySqlCommand(Query, Conn)
            AddParameters(Cmd, forUpdate:=False) ' forUpdate False -> always set gambar param (NULL allowed)

            Dim result As Integer = Cmd.ExecuteNonQuery()

            If result > 0 Then
                MessageBox.Show("Barang berhasil disimpan!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            Else
                MessageBox.Show("Gagal menyimpan barang!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error menyimpan data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdateBarang()
        Try
            OpenConnection()

            ' Cek kode barang sudah digunakan oleh barang lain
            If TextBox1.Text <> originalKodeBarang Then
                Query = "SELECT COUNT(*) FROM tb_barang WHERE kode_barang = @kode AND id_barang != @id"
                Cmd = New MySqlCommand(Query, Conn)
                Cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
                Cmd.Parameters.AddWithValue("@id", BarangId)
                Dim count As Integer = Convert.ToInt32(Cmd.ExecuteScalar())

                If count > 0 Then
                    MessageBox.Show("Kode barang sudah digunakan!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    CloseConnection()
                    Return
                End If
            End If

            ' Jika gambar baru diupload (imageBytes IsNot Nothing) -> update gambar juga.
            ' Jika tidak ada gambar baru -> jangan set kolom gambar agar tidak menjadi NULL.
            Dim updateQuery As String
            If imageBytes IsNot Nothing Then
                updateQuery = "UPDATE tb_barang SET kode_barang = @kode, nama_barang = @nama, kategori = @kategori, " &
                              "stok = @stok, sedang_dipinjam = @sedang_dipinjam, stok_tersedia = @stok_tersedia, " &
                              "rusak = @rusak, deskripsi = @deskripsi, gambar = @gambar WHERE id_barang = @id"
            Else
                updateQuery = "UPDATE tb_barang SET kode_barang = @kode, nama_barang = @nama, kategori = @kategori, " &
                              "stok = @stok, sedang_dipinjam = @sedang_dipinjam, stok_tersedia = @stok_tersedia, " &
                              "rusak = @rusak, deskripsi = @deskripsi WHERE id_barang = @id"
            End If

            Cmd = New MySqlCommand(updateQuery, Conn)
            AddParameters(Cmd, forUpdate:=True) ' forUpdate True -> gambar param hanya ditambahkan bila imageBytes IsNot Nothing
            Cmd.Parameters.AddWithValue("@id", BarangId)

            Dim result As Integer = Cmd.ExecuteNonQuery()

            If result > 0 Then
                MessageBox.Show("Barang berhasil diupdate!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            Else
                MessageBox.Show("Gagal mengupdate barang!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            CloseConnection()
        Catch ex As Exception
            MessageBox.Show("Error mengupdate data: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    ''' <summary>
    ''' Tambah parameter ke MySqlCommand.
    ''' Jika forUpdate=True maka parameter gambar hanya ditambahkan bila imageBytes tidak Nothing.
    ''' Jika forUpdate=False maka selalu tambahkan parameter @gambar (NULL jika imageBytes Nothing).
    ''' </summary>
    Private Sub AddParameters(cmd As MySqlCommand, Optional forUpdate As Boolean = False)
        cmd.Parameters.Clear()
        cmd.Parameters.AddWithValue("@kode", TextBox1.Text)
        cmd.Parameters.AddWithValue("@nama", TextBox2.Text)

        ' mapping kategori string -> int
        Dim kategoriId As Integer = GetKategoriId(If(ComboBox1.SelectedItem IsNot Nothing, ComboBox1.SelectedItem.ToString(), ""))
        cmd.Parameters.AddWithValue("@kategori", kategoriId)

        Dim stokVal As Integer = 0
        Dim pinjamVal As Integer = 0
        Dim tersediaVal As Integer = 0
        Dim rusakVal As Integer = 0

        Integer.TryParse(TextBox4.Text, stokVal)
        Integer.TryParse(TextBox5.Text, pinjamVal)
        Integer.TryParse(TextBox6.Text, tersediaVal)
        Integer.TryParse(TextBox7.Text, rusakVal)

        cmd.Parameters.AddWithValue("@stok", stokVal)
        cmd.Parameters.AddWithValue("@sedang_dipinjam", pinjamVal)
        cmd.Parameters.AddWithValue("@stok_tersedia", tersediaVal)
        cmd.Parameters.AddWithValue("@rusak", rusakVal)
        cmd.Parameters.AddWithValue("@deskripsi", TextBox8.Text)

        If forUpdate Then
            ' update: hanya tambahkan gambar jika ada gambar baru
            If imageBytes IsNot Nothing Then
                Dim p = New MySqlParameter("@gambar", MySqlDbType.MediumBlob)
                p.Value = imageBytes
                cmd.Parameters.Add(p)
            End If
        Else
            ' insert: selalu tambahkan param gambar (boleh DBNull.Value)
            If imageBytes IsNot Nothing Then
                Dim p = New MySqlParameter("@gambar", MySqlDbType.MediumBlob)
                p.Value = imageBytes
                cmd.Parameters.Add(p)
            Else
                Dim p = New MySqlParameter("@gambar", MySqlDbType.MediumBlob)
                p.Value = DBNull.Value
                cmd.Parameters.Add(p)
            End If
        End If
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        ' Cancel
        Me.DialogResult = DialogResult.Cancel
        Me.Close()
    End Sub

    ' Validasi input angka saja untuk field numeric
    Private Sub NumericTextBox_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox4.KeyPress, TextBox5.KeyPress, TextBox6.KeyPress, TextBox7.KeyPress
        If Not Char.IsDigit(e.KeyChar) AndAlso Not Char.IsControl(e.KeyChar) Then
            e.Handled = True
        End If
    End Sub

    ' --- Helper: mapping kategori string <-> id (sesuaikan bila Anda punya tabel kategori nyata) ---
    Private Function GetKategoriId(nama As String) As Integer
        Select Case nama
            Case "Peralatan Elektronik" : Return 1
            Case "Peralatan Laboratorium" : Return 2
            Case "Perangkat Jaringan" : Return 3
            Case "Buku dan Media Pembelajaran" : Return 4
            Case "Perabot" : Return 5
            Case Else : Return 0 ' 0 = belum di-set / unknown
        End Select
    End Function

    Private Function GetKategoriName(id As Integer) As String
        Select Case id
            Case 1 : Return "Peralatan Elektronik"
            Case 2 : Return "Peralatan Laboratorium"
            Case 3 : Return "Perangkat Jaringan"
            Case 4 : Return "Buku dan Media Pembelajaran"
            Case 5 : Return "Perabot"
            Case Else : Return Nothing
        End Select
    End Function
End Class