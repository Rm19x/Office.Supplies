' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : system_greeting.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

Dim objShell, objNetwork, strUserName, intHour, strGreeting, strMessage, intResponse

Set objShell = CreateObject("WScript.Shell")
Set objNetwork = CreateObject("WScript.Network")

strUserName = objNetwork.UserName

intHour = Hour(Now)

If intHour >= 4 And intHour < 11 Then
    strGreeting = "Selamat Pagi"
ElseIf intHour >= 11 And intHour < 15 Then
    strGreeting = "Selamat Siang"
ElseIf intHour >= 15 And intHour < 18 Then
    strGreeting = "Selamat Sore"
Else
    strGreeting = "Selamat Malam"
End If

' Menyusun pesan sambutan profesional khas korporat
strMessage = strGreeting & ", " & strUserName & "!" & vbCrLf & vbCrLf & _
             "Selamat datang kembali di lingkungan kerja operasional." & vbCrLf & _
             "Pastikan koneksi jaringan kantor Anda sudah terhubung dengan aman." & vbCrLf & vbCrLf & _
             "Sistem ini dioptimalkan oleh: Mr.Rm19" & vbCrLf & _
             "Kunjungi repositori resmi di: github.com/Rm19x" & vbCrLf & vbCrLf & _
             "Apakah Anda ingin membuka halaman GitHub pengembang sekarang?"

' Menampilkan kotak dialog interaktif (64 = Icon Informasi + 4 = Tombol Yes dan No)
intResponse = MsgBox(strMessage, 64 + 4, "Office Supplies by Mr.Rm19 - System Greeting")

' Jika user memilih 'Yes' (nilai return 6), buka link GitHub di browser utama
If intResponse = 6 Then
    objShell.Run "https://github.com/Rm19x"
End If

Set objNetwork = Nothing
Set objShell = Nothing