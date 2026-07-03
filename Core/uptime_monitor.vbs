' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : uptime_monitor.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objWMIService, colOS, objOS, objNetwork
Dim strComputer, strComputerName, strLastBoot, dtmBootDate, dtmNow
Dim lngMinutes, lngHours, lngDays, strUptimeMessage, strFinalOutput

Set objNetwork = CreateObject("WScript.Network")
strComputerName = objNetwork.ComputerName
strComputer = "."

' Menghubungkan ke layanan WMI Windows
Set objWMIService = GetObject("winmgmts:\\" & strComputer & "\root\cimv2")

' Mengambil data dari class Win32_OperatingSystem
Set colOS = objWMIService.ExecQuery("Select * from Win32_OperatingSystem")

For Each objOS In colOS
    strLastBoot = objOS.LastBootUpTime
Next

' Format bawaan WMI LastBootUpTime adalah: YYYYMMDDHHMMSS...
' Kita perlu memecah string tersebut agar bisa dikonversi menjadi format tanggal VBScript
If Trim(strLastBoot) <> "" Then
    dtmBootDate = CDate(Mid(strLastBoot, 5, 2) & "/" & _
                        Mid(strLastBoot, 7, 2) & "/" & _
                        Left(strLastBoot, 4) & " " & _
                        Mid(strLastBoot, 9, 2) & ":" & _
                        Mid(strLastBoot, 11, 2) & ":" & _
                        Mid(strLastBoot, 13, 2))
    
    dtmNow = Now
    
    ' Menghitung total selisih menit antara waktu sekarang dengan waktu booting
    lngMinutes = DateDiff("n", dtmBootDate, dtmNow)
    
    ' Mengonversi total menit ke dalam format Hari, Jam, dan Menit
    lngDays = Int(lngMinutes / 1440)
    lngMinutes = lngMinutes Mod 1440
    lngHours = Int(lngMinutes / 60)
    lngMinutes = lngMinutes Mod 60
    
    ' Menyusun string durasi menyala PC
    strUptimeMessage = lngDays & " Hari, " & lngHours & " Jam, " & lngMinutes & " Menit"
Else
    strUptimeMessage = "Gagal mengambil data sistem."
End If

' Menyusun output akhir pesan informasi korporat
strFinalOutput = "=========================================" & vbCrLf & _
                 "         SISTEM UPTIME MONITOR          " & vbCrLf & _
                 "=========================================" & vbCrLf & _
                 "Nama Komputer : " & strComputerName & vbCrLf & _
                 "Waktu Booting : " & dtmBootDate & vbCrLf & _
                 "Durasi Menyala: " & strUptimeMessage & vbCrLf & _
                 "=========================================" & vbCrLf & _
                 "Powered by    : Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Developer     : Mr.Rm19" & vbCrLf & _
                 "Official Code : https://github.com/Rm19x" & vbCrLf & _
                 "========================================="

' Menampilkan informasi ke layar dalam bentuk GUI Box (Icon Informasi = 64)
MsgBox strFinalOutput, 64, "Office Supplies by Mr.Rm19 - Uptime Monitor"

' Membersihkan objek dari memori
Set objNetwork = Nothing
Set objWMIService = Nothing