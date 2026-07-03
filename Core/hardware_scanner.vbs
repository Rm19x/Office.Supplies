' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : hardware_scanner.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

On Error Resume Next

Dim objWMIService, objNetwork, objFSO, objLogFile
Dim strComputer, strComputerName, strFileName, strReportPath
Dim colProcessor, objProcessor, colOS, objOS, colMemory, objMemory, colDisk, objDisk
Dim strCPU, strOS, dblRAM, strDisks, strModel, colComputer, objComputer

Set objNetwork = CreateObject("WScript.Network")
Set objFSO = CreateObject("Scripting.FileSystemObject")

strComputerName = objNetwork.ComputerName
strComputer = "."

strReportPath = objFSO.GetParentFolderName(WScript.ScriptPosition)
strFileName = strReportPath & "\Audit_" & strComputerName & ".txt"

Set objWMIService = GetObject("winmgmts:\\" & strComputer & "\root\cimv2")

Set colComputer = objWMIService.ExecQuery("Select * from Win32_ComputerSystem")
For Each objComputer in colComputer
    strModel = Trim(objComputer.Manufacturer) & " - " & Trim(objComputer.Model)
    dblRAM = Round(objComputer.TotalPhysicalMemory / (1024^3), 2) ' Konversi ke GB
Next

Set colProcessor = objWMIService.ExecQuery("Select * from Win32_Processor")
For Each objProcessor in colProcessor
    strCPU = Trim(objProcessor.Name)
Next

Set colOS = objWMIService.ExecQuery("Select * from Win32_OperatingSystem")
For Each objOS in colOS
    strOS = objOS.Caption & " (" & objOS.OSArchitecture & ")"
Next

strDisks = ""
Set colDisk = objWMIService.ExecQuery("Select * from Win32_LogicalDisk Where DriveType = 3")
For Each objDisk in colDisk
    strDisks = strDisks & "   Drive " & objDisk.DeviceID & " -> Total: " & _
               Round(objDisk.Size / (1024^3), 1) & " GB | Bebas: " & _
               Round(objDisk.FreeSpace / (1024^3), 1) & " GB" & vbCrLf
Next

Set objLogFile = objFSO.CreateTextFile(strFileName, True)

' Menulis hasil audit ke dalam file teks dengan format yang rapi
objLogFile.WriteLine "===================================================="
objLogFile.WriteLine "       LAPORAN AUDIT SPESIFIKASI KOMPUTER           "
objLogFile.WriteLine "===================================================="
objLogFile.WriteLine "Waktu Audit    : " & Now
objLogFile.WriteLine "Nama Komputer  : " & strComputerName
objLogFile.WriteLine "User Aktif     : " & objNetwork.UserName
objLogFile.WriteLine "----------------------------------------------------"
objLogFile.WriteLine "Model Sistem   : " & strModel
objLogFile.WriteLine "Sistem Operasi : " & strOS
objLogFile.WriteLine "Prosesor (CPU) : " & strCPU
objLogFile.WriteLine "Total RAM      : " & dblRAM & " GB"
objLogFile.WriteLine "----------------------------------------------------"
objLogFile.WriteLine "Informasi Penyimpanan (Storage):"
objLogFile.WriteLine strDisks
objLogFile.WriteLine "===================================================="
objLogFile.WriteLine "Diinspeksi oleh : Office Supplies by Mr.Rm19"
objLogFile.WriteLine "Developer       : Mr.Rm19"
objLogFile.WriteLine "GitHub Official : https://github.com/Rm19x"
objLogFile.WriteLine "===================================================="

objLogFile.Close

MsgBox "Audit Spesifikasi Hardware Selesai!" & vbCrLf & _
       "Laporan disimpan dengan nama: Audit_" & strComputerName & ".txt", 64, "Office Supplies by Mr.Rm19"

Set objNetwork = Nothing
Set objFSO = Nothing
Set objWMIService = Nothing
