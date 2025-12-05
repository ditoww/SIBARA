Public Class Form9

    Private Sub Form9_Load(sender As Object, e As EventArgs) Handles MyBase.Load

    End Sub

    Private Sub RadioButton1_CheckedChanged(sender As Object, e As EventArgs) Handles RadioButton1.CheckedChanged
        'radiobutton data barang untuk memilih data barang, jadi misal admin memilih data barang maka nanti di tabel akan muncul tabel data barang dan bisa di export
    End Sub

    Private Sub RadioButton2_CheckedChanged(sender As Object, e As EventArgs) Handles RadioButton2.CheckedChanged
        'radiobutton datapeminjaman jadi misal admin memilih data peminjaman maka nanti di tabel akan muncul tabel data barang dan bisa di export
    End Sub


    Private Sub DateTimePicker1_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker1.ValueChanged
        'periode "dari"
    End Sub

    Private Sub DateTimePicker2_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker2.ValueChanged
        'periode "sampai "
    End Sub
End Class