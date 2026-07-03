' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : safe_scheduler.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objShell, intTargetHour, intCurrentHour, intResponse, strMessage

Set objShell = CreateObject("WScript.Shell")

' Menentukan target jam otomatis shutdown (Format 24 jam. Contoh: 21 = Jam 9 Malam)
intTargetHour = 21

' Mengambil jam sistem saat ini
intCurrentHour = Hour(Now)

' Jika jam sistem saat ini sudah memasuki atau melewati target jam malam
If intCurrentHour >= intTargetHour Then

    ' Menyusun pesan peringatan interaktif kepada karyawan kantor
    strMessage = "PERINGATAN OPERASIONAL KANTOR:" & vbCrLf & _
                 "Jam kerja standar telah berakhir. Komputer ini dijadwalkan untuk" & vbCrLf & _
                 "otomatis SHUTDOWN dalam 60 detik demi efisiensi energi listrik." & vbCrLf & vbCrLf & _
                 "Sistem Manajemen: Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Pengembang       : Mr.Rm19 (github.com/Rm19x)" & vbCrLf & vbCrLf & _
                 "Klik 'Cancel' jika Anda sedang lembur dan ingin membatalkan perintah ini."

    ' Memunculkan popup interaktif dengan timeout otomatis 60 detik
    ' 49 = Kombinasi tombol OK + Cancel, serta Icon Peringatan (Exclamation)
    intResponse = objShell.Popup(strMessage, 60, "Office Supplies by Mr.Rm19 - Power Scheduler", 49)

    ' Penjelasan Kondisi Respon:
    ' -1 = Waktu habis / Timeout 60 detik terpenuhi tanpa aksi dari user
    '  1 = User menekan tombol OK
    '  2 = User menekan tombol Cancel
    
    If intResponse = -1 Or intResponse = 1 Then
        ' Jika waktu habis atau user menekan OK, picu perintah shutdown Windows secara aman
        ' Parameter: shutdown.exe /s (shutdown) /t 10 (jeda 10 detik terakhir) /f (paksa tutup aplikasi crash)
        objShell.Run "shutdown.exe /s /t 10 /f", 0, False
    ElseIf intResponse = 2 Then
        ' Jika karyawan menekan 'Cancel', batalkan proses dan munculkan konfirmasi senyap
        MsgBox "Shutdown otomatis dibatalkan. Selamat melanjutkan pekerjaan lembur Anda.", 64, "Office Supplies by Mr.Rm19"
    End If

End If

' Bersihkan objek dari memori
Set objShell = Nothing