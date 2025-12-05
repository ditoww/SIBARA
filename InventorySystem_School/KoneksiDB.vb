Imports MySql.Data.MySqlClient

Module KoneksiDB
    Public Conn As MySqlConnection
    Public Cmd As MySqlCommand
    Public Rd As MySqlDataReader
    Public Da As MySqlDataAdapter
    Public Ds As DataSet
    Public Query As String

    Public Sub OpenConnection()
        Try
            Dim connectionString As String = "Server=localhost;Database=sistem_inventaris_sekolah;User Id=root;Password=;"
            Conn = New MySqlConnection(connectionString)
            If Conn.State = ConnectionState.Closed Then
                Conn.Open()
            End If
        Catch ex As Exception
            MessageBox.Show("Koneksi database gagal: " & ex.Message & vbCrLf & "Pastikan MySQL server sedang berjalan!", "Error Koneksi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Public Sub CloseConnection()
        Try
            If Conn IsNot Nothing AndAlso Conn.State = ConnectionState.Open Then
                Conn.Close()
            End If
        Catch ex As Exception
            ' Silent close
        End Try
    End Sub
End Module