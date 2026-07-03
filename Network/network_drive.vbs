' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : network_drive.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objNetwork, objFSO, strRemotePath1, strRemotePath2, strDriveLetter1, strDriveLetter2
Dim strMessage

Set objNetwork = CreateObject("WScript.Network")
Set objFSO = CreateObject("Scripting.FileSystemObject")

' ====================================================================
' KONFIGURASI DRIVE LETTER DAN ALAMAT SERVER KANTOR
' Sesuaikan huruf drive dan alamat folder server dengan jaringan kantor Anda.
' ====================================================================
strDriveLetter1 = "Z:"
strRemotePath1  = "\\192.168.1.100\Public_Share"

strDriveLetter2 = "Y:"
strRemotePath2  = "\\192.168.1.100\Finance_Dept"

' --- PROSES MAPPING DRIVE 1 (DRIVE Z:) ---
' Cek jika drive Z: sudah digunakan, lepaskan koneksi lamanya secara paksa
If objFSO.DriveExists(strDriveLetter1) Then
    objNetwork.RemoveNetworkDrive strDriveLetter1, True, True
End If

' Hubungkan ke server untuk Drive Z:
' Parameter: Path, Update Profile (True agar permanen setelah reboot), Simpan Kredensial (False)
objNetwork.MapNetworkDrive strDriveLetter1, strRemotePath1, True

' --- PROSES MAPPING DRIVE 2 (DRIVE Y:) ---
' Cek jika drive Y: sudah digunakan, lepaskan koneksi lamanya secara paksa
If objFSO.DriveExists(strDriveLetter2) Then
    objNetwork.RemoveNetworkDrive strDriveLetter2, True, True
End If

' Hubungkan ke server untuk Drive Y:
objNetwork.MapNetworkDrive strDriveLetter2, strRemotePath2, True

' --- VERIFIKASI HASIL MAPPING ---
' Memastikan apakah proses mapping berhasil dieksekusi tanpa error jaringan
If Err.Number = 0 Then
    strMessage = "PROSES KONEKSI NETWORK DRIVE BERHASIL!" & vbCrLf & vbCrLf & _
                 "Berhasil memetakan folder jaringan kantor:" & vbCrLf & _
                 " - " & strDriveLetter1 & " -> " & strRemotePath1 & vbCrLf & _
                 " - " & strDriveLetter2 & " -> " & strRemotePath2 & vbCrLf & vbCrLf & _
                 "Silakan cek File Explorer (This PC) Anda." & vbCrLf & vbCrLf & _
                 "Sistem Manajemen: Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Pengembang       : Mr.Rm19 (github.com/Rm19x)"
                 
    MsgBox strMessage, 64, "Office Supplies by Mr.Rm19 - Network Drive"
Else
    ' Jika server down atau komputer tidak se-segmen dengan IP File Server
    strMessage = "PROSES KONEKSI NETWORK DRIVE GAGAL!" & vbCrLf & vbCrLf & _
                 "Detail Kendala: File Server kantor tidak dapat dijangkau." & vbCrLf & _
                 "Langkah Solusi:" & vbCrLf & _
                 "1. Pastikan Anda sudah terhubung ke Wi-Fi atau LAN Kantor." & vbCrLf & _
                 "2. Jika bekerja dari luar kantor (WFH), pastikan VPN sudah aktif." & vbCrLf & vbCrLf & _
                 "Error Info: " & Err.Number & " - " & Err.Description
                 
    MsgBox strMessage, 16, "Office Supplies by Mr.Rm19 - Connection Error"
End If

' Membersihkan objek dari memori sistem
Set objNetwork = Nothing
Set objFSO = Nothing
