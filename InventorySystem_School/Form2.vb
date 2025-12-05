Imports System.Security.Cryptography
Imports System.Text
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports MySql.Data.MySqlClient

Public Class Form2
    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        'button daftar disini - Tampilkan form signup
        Dim formSignIn As New Form1()
        formSignIn.Show()
        Me.Hide()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        RegisterUser()
    End Sub

    Private Sub RegisterUser()
        Dim name As String = TextBox4.Text.Trim()
        Dim username As String = TextBox5.Text.Trim()
        Dim password As String = TextBox6.Text.Trim()

        ' Validasi input
        If username = "" Or name = "" Or password = "" Then
            MessageBox.Show("Semua field harus diisi!", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            OpenConnection()

            ' Cek apakah username sudah ada
            Query = "SELECT username FROM user WHERE username = @username"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@username", username)

            Rd = Cmd.ExecuteReader()

            If Rd.HasRows Then
                Rd.Close()
                CloseConnection()
                MessageBox.Show("Username sudah digunakan!", "Gagal", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            Rd.Close()

            ' Simpan user baru
            Dim hashedPassword As String = HashPassword(password)

            Query = "INSERT INTO user (username, nama, password) VALUES (@username, @nama, @password)"
            Cmd = New MySqlCommand(Query, Conn)
            Cmd.Parameters.AddWithValue("@nama", name)
            Cmd.Parameters.AddWithValue("@username", username)
            Cmd.Parameters.AddWithValue("@password", hashedPassword)

            Cmd.ExecuteNonQuery()

            MessageBox.Show("Registrasi berhasil! Silakan login.", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)

            CloseConnection()

            ' Setelah daftar bisa diarahkan ke login
            Me.Hide()
            Dim loginForm As New Form1()
            loginForm.Show()

        Catch ex As Exception
            MessageBox.Show("Error saat register: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    Private Function HashPassword(password As String) As String
        Using sha256 As SHA256 = SHA256.Create()
            Dim bytes As Byte() = sha256.ComputeHash(Encoding.UTF8.GetBytes(password))
            Dim builder As New StringBuilder()
            For i As Integer = 0 To bytes.Length - 1
                builder.Append(bytes(i).ToString("x2"))
            Next
            Return builder.ToString()
        End Using
    End Function
End Class