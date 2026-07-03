' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : bulk_deployment.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objShell, objFSO, strInstallerPath1, strInstallerPath2
Dim strArgs1, strArgs2, intResult1, intResult2, strMessage

Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

' ====================================================================
' KONFIGURASI PATH INSTALLER KANTOR
' Tentukan lokasi file installer (bisa dari folder jaringan / shared folder)
' ====================================================================
strInstallerPath1 = "\\192.168.1.100\Software_Share\7zip.msi"
strInstallerPath2 = "\\192.168.1.100\Software_Share\AnyDesk.exe"

' Parameter eksekusi senyap (Silent Arguments)
' /qn = Quiet, No UI untuk paket MSI
' /S  = Silent untuk installer EXE (sesuaikan dengan jenis installer engine-nya)
strArgs1 = " /qn /norestart"
strArgs2 = " --silent"

' --- EKSEKUSI INSTALASI SOFTWARE 1 (7-Zip) ---
If objFSO.FileExists(strInstallerPath1) Then
    ' Melakukan instalasi senyap menggunakan msiexec
    ' Parameter 0 = Jalankan di background (sembunyi), True = Tunggu hingga proses selesai
    intResult1 = objShell.Run("msiexec.exe /i """ & strInstallerPath1 & """" & strArgs1, 0, True)
Else
    intResult1 = -1 ' File installer tidak ditemukan
End If

' --- EKSEKUSI INSTALASI SOFTWARE 2 (AnyDesk) ---
If objFSO.FileExists(strInstallerPath2) Then
    ' Melakukan instalasi senyap untuk file EXE
    intResult2 = objShell.Run("""" & strInstallerPath2 & """" & strArgs2, 0, True)
Else
    intResult2 = -1
End If

' --- VERIFIKASI DAN NOTIFIKASI ---
If intResult1 = 0 Or intResult2 = 0 Then
    strMessage = "PROSES DEPLOYMENT SOFTWARE SELESAI!" & vbCrLf & vbCrLf & _
                 "Status Instalasi Paket 1: " & intResult1 & " (0 = Sukses)" & vbCrLf & _
                 "Status Instalasi Paket 2: " & intResult2 & " (0 = Sukses)" & vbCrLf & vbCrLf & _
                 "Sistem Otomatisasi: Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Pengembang       : Mr.Rm19 (github.com/Rm19x)"
    
    MsgBox strMessage, 64, "Office Supplies by Mr.Rm19 - Bulk Deployment"
Else
    strMessage = "PROSES DEPLOYMENT GAGAL ATAU MELEWATI INSTALASI!" & vbCrLf & vbCrLf & _
                 "Pastikan file installer tersedia di shared folder jaringan kantor " & vbCrLf & _
                 "dan script dijalankan dengan hak akses administrator."
                 
    MsgBox strMessage, 48, "Office Supplies by Mr.Rm19 - Deployment Warning"
End If

Set objShell = Nothing
Set objFSO = Nothing
