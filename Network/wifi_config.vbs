' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : wifi_config.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objShell, objFSO, objXMLFile
Dim strSSID, strPassword, strXMLPath, strXMLContent, strCommand, intResult, strMessage

Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

' ====================================================================
' KONFIGURASI WIFI KANTOR
' Silakan sesuaikan nama Wi-Fi (SSID) dan Password di bawah ini.
' ====================================================================
strSSID = "WIFI-UTAMA-KANTOR"
strPassword = "PasswordKantorSuperRahasia123"

' Menentukan lokasi file XML sementara untuk profil Wi-Fi
strXMLPath = objShell.ExpandEnvironmentStrings("%TEMP%") & "\wifi_profile.xml"

' Menyusun struktur data XML Profil Wi-Fi standar Windows (WPA2-PSK AES)
strXMLContent = "<?xml version=""1.0""?>" & vbCrLf & _
"<WLANProfile xmlns=""http://www.microsoft.com/networking/WLAN/profile/v1"">" & vbCrLf & _
"    <name>" & strSSID & "</name>" & vbCrLf & _
"    <SSIDConfig>" & vbCrLf & _
"        <SSID>" & vbCrLf & _
"            <name>" & strSSID & "</name>" & vbCrLf & _
"        </SSID>" & vbCrLf & _
"    </SSIDConfig>" & vbCrLf & _
"    <connectionType>ESS</connectionType>" & vbCrLf & _
"    <connectionMode>auto</connectionMode>" & vbCrLf & _
"    <MSM>" & vbCrLf & _
"        <security>" & vbCrLf & _
"            <authEncryption>" & vbCrLf & _
"                <authentication>WPA2PSK</authentication>" & vbCrLf & _
"                <encryption>AES</encryption>" & vbCrLf & _
"                <useOneX>false</useOneX>" & vbCrLf & _
"            </authEncryption>" & vbCrLf & _
"            <sharedKey>" & vbCrLf & _
"                <keyType>passPhrase</keyType>" & vbCrLf & _
"                <protected>false</protected>" & vbCrLf & _
"                <keyMaterial>" & strPassword & "</keyMaterial>" & vbCrLf & _
"            </sharedKey>" & vbCrLf & _
"        </security>" & vbCrLf & _
"    </MSM>" & vbCrLf & _
"</WLANProfile>"

' 1. Membuat dan menulis file XML profil Wi-Fi ke folder Temp
Set objXMLFile = objFSO.CreateTextFile(strXMLPath, True)
objXMLFile.Write strXMLContent
objXMLFile.Close

' 2. Mengeksekusi perintah Netsh untuk mengimpor file XML ke sistem Windows
' Parameter 0 = Jalankan di background (senyap), True = Tunggu proses hingga selesai
strCommand = "cmd.exe /c netsh wlan add profile filename=""" & strXMLPath & """"
intResult = objShell.Run(strCommand, 0, True)

' 3. Menghapus file XML sementara dari folder Temp demi keamanan data (Keamanan Kredensial)
If objFSO.FileExists(strXMLPath) Then
    objFSO.DeleteFile strXMLPath, True
End If

' 4. Memverifikasi apakah profil Wi-Fi berhasil ditambahkan ke Windows
If intResult = 0 And Err.Number = 0 Then
    strMessage = "KONFIGURASI WI-FI OTOMATIS SUKSES!" & vbCrLf & vbCrLf & _
                 "Profil Jaringan '" & strSSID & "' telah berhasil dipasang." & vbCrLf & _
                 "Laptop karyawan akan otomatis terhubung saat sinyal terdeteksi." & vbCrLf & vbCrLf & _
                 "Sistem Keamanan: Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Pengembang       : Mr.Rm19 (github.com/Rm19x)"
                 
    MsgBox strMessage, 64, "Office Supplies by Mr.Rm19 - Wi-Fi Configurator"
Else
    strMessage = "KONFIGURASI WI-FI GAGAL!" & vbCrLf & vbCrLf & _
                 "Kemungkinan Kendala:" & vbCrLf & _
                 "1. Fitur WLAN Service (Wireless) di komputer ini mati." & vbCrLf & _
                 "2. Hak akses administrator diperlukan." & vbCrLf & vbCrLf & _
                 "Hubungi Admin IT untuk penanganan lebih lanjut."
                 
    MsgBox strMessage, 16, "Office Supplies by Mr.Rm19 - System Error"
End If

' Bersihkan objek dari memori sistem
Set objShell = Nothing
Set objFSO = Nothing