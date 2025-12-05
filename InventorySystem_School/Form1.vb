Imports System.Data.SqlClient
Imports System.Security.Cryptography
Imports System.Text
Imports MySql.Data.MySqlClient

Public Class Form1
    ' ============================
    ' Variabel Koneksi Database
    ' ============================
    Private Conn As MySqlConnection
    Private Cmd As MySqlCommand
    Private Rd As MySqlDataReader
    Private Query As String
    Private ConnString As String = "server=localhost;port=3306;username=root;password=;database=sistem_inventaris_sekolah"

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' Set password character to *
        TextBox2.UseSystemPasswordChar = True
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        'button LOGIN - Proses Login
        LoginUser()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        'button Belum punya akun? - Tampilkan form signup
        Dim formSignUp As New Form2()
        formSignUp.Show()
        Me.Hide()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        'button daftar disini - Tampilkan form signup
        Dim formSignUp As New Form2()
        formSignUp.Show()
        Me.Hide()
    End Sub

    ' ============================
    ' TOMBOL LOGIN LANGSUNG (Manual tanpa Handles)
    ' ============================
    Private Sub Button4_Click(sender As Object, e As EventArgs)
        ' Untuk tombol login langsung yang dibuat manual
        LoginLangsung()
    End Sub

    ' ============================
    ' TOMBOL EXIT (Manual tanpa Handles)
    ' ============================
    Private Sub Button5_Click(sender As Object, e As EventArgs)
        Application.Exit()
    End Sub

    ' ============================
    ' PROSES LOGIN DENGAN DATABASE
    ' ============================
    Private Sub LoginUser()
        ' OPSI: Login langsung saja untuk sementara
        LoginLangsung()
    End Sub

    ' ============================
    ' LOGIN LANGSUNG TANPA VALIDASI
    ' ============================
    Private Sub LoginLangsung()
        ' Validasi input minimal
        If String.IsNullOrEmpty(TextBox1.Text.Trim()) Then
            MessageBox.Show("Username harus diisi!", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Me.Hide() ' Sembunyikan form login
        Dim dashboard As New Form3()
        dashboard.Show()

        ' Optional: Tampilkan pesan welcome
        MessageBox.Show("Login berhasil! Selamat datang " & TextBox1.Text.Trim(), "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    ' ============================
    ' FUNGSI HASH PASSWORD
    ' ============================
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

    ' ============================
    ' EVENT KEYPRESS UNTUK NAVIGASI
    ' ============================

    ' Enter key di password untuk login
    Private Sub TextBox2_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox2.KeyPress
        If e.KeyChar = ChrW(Keys.Enter) Then
            LoginUser()
        End If
    End Sub

    ' Enter key di username untuk pindah ke password
    Private Sub TextBox1_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TextBox1.KeyPress
        If e.KeyChar = ChrW(Keys.Enter) Then
            TextBox2.Focus()
        End If
    End Sub
End Class