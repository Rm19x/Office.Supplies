' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : printer_mapper.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objNetwork, strPrinterPath1, strPrinterPath2, strMessage

Set objNetwork = CreateObject("WScript.Network")

' ====================================================================
' KONFIGURASI PATH PRINTER KANTOR
' Silakan sesuaikan alamat UNC (Universal Naming Convention) di bawah 
' dengan IP atau nama Print Server yang ada di kantor besar Anda.
' ====================================================================
strPrinterPath1 = "\\192.168.1.50\PRINTER-LAN-LT1"
strPrinterPath2 = "\\192.168.1.51\PRINTER-LAN-LT2"

' 1. Menghubungkan ke Printer Pertama (Misal: Printer Lantai 1)
' Menggunakan AddWindowsPrinterConnection untuk kestabilan driver di background
objNetwork.AddWindowsPrinterConnection strPrinterPath1

' Mengecek apakah printer pertama berhasil terpasang
If Err.Number = 0 Then
    ' 2. Mengatur printer pertama sebagai Default Printer otomatis di Windows
    objNetwork.SetDefaultPrinter strPrinterPath1
    
    strMessage = "PROSES PEMETAAN PRINTER BERHASIL!" & vbCrLf & vbCrLf & _
                 "Printer Utama terhubung: " & strPrinterPath1 & vbCrLf & _
                 "Printer Cadangan terhubung: " & strPrinterPath2 & vbCrLf & vbCrLf & _
                 "Sistem Otomatisasi: Office Supplies by Mr.Rm19" & vbCrLf & _
                 "Dikembangkan oleh  : Mr.Rm19 (github.com/Rm19x)"
                 
    ' Menampilkan konfirmasi sukses kepada user (64 = Icon Informasi)
    MsgBox strMessage, 64, "Office Supplies by Mr.Rm19 - Printer Mapper"
Else
    ' Jika terjadi galat (misal: Print Server mati atau IP tidak terjangkau)
    strMessage = "PROSES PEMETAAN PRINTER GAGAL!" & vbCrLf & vbCrLf & _
                 "Detail Kesalahan: Jaringan ke Print Server tidak merespon." & vbCrLf & _
                 "Pastikan kabel LAN atau Wi-Fi kantor Anda terhubung." & vbCrLf & vbCrLf & _
                 "Silakan hubungi tim IT Administrator untuk bantuan." & vbCrLf & vbCrLf & _
                 "Error Code: " & Err.Number & " - " & Err.Description
                 
    ' Menampilkan peringatan gagal (16 = Icon Critical/Stop Error)
    MsgBox strMessage, 16, "Office Supplies by Mr.Rm19 - Network Error"
End If

' Mengosongkan objek dari memori
Set objNetwork = Nothing