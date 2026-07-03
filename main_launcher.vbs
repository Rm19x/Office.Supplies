' ====================================================================
' Tool Name   : Office Supplies by Mr.Rm19
' Module      : main_launcher.vbs
' Author      : Mr.Rm19
' GitHub      : https://github.com/Rm19x
' ====================================================================

Option Explicit

Dim objShell, objFSO, strScriptPath, strMenu, strChoice, strTargetScript

Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

strScriptPath = objFSO.GetParentFolderName(WScript.ScriptPosition)

Do
    strMenu = "==================================================" & vbCrLf & _
              "       OFFICE SUPPLIES MAIN MENU - Mr.Rm19        " & vbCrLf & _
              "==================================================" & vbCrLf & _
              "Silakan pilih nomor modul yang ingin dijalankan:" & vbCrLf & vbCrLf & _
              " [1] Core - System Greeting " & vbCrLf & _
              " [2] Core - Hardware Asset Scanner " & vbCrLf & _
              " [3] Core - Uptime Monitor " & vbCrLf & _
              " [4] Core - Safe Shutdown Scheduler " & vbCrLf & _
              " [5] Network - Auto-Mapping Printer" & vbCrLf & _
              " [6] Network - Network Drive Connector " & vbCrLf & _
              " [7] Network - Wi-Fi Auto-Configurator" & vbCrLf & _
              " [8] Maintenance - Bulk Software Deployment" & vbCrLf & _
              " [9] Maintenance - Browser Cache Purger " & vbCrLf & _
              " [10] Maintenance - Remote Process Killer " & vbCrLf & _
              " [11] Maintenance - Shortcut Deployment " & vbCrLf & vbCrLf & _
              " [0] Keluar Aplikasi" & vbCrLf & _
              "==================================================" & vbCrLf & _
              "Developer: Mr.Rm19 | GitHub: github.com/Rm19x"

    strChoice = InputBox(strMenu, "Office Supplies by Mr.Rm19 - Launcher", "1")

    If strChoice = "" Or strChoice = "0" Then 
        Exit Do 
    End If

    strTargetScript = ""

    Select Case Trim(strChoice)
        Case "1"  : strTargetScript = strScriptPath & "\Core\system_greeting.vbs"
        Case "2"  : strTargetScript = strScriptPath & "\Core\hardware_scanner.vbs"
        Case "3"  : strTargetScript = strScriptPath & "\Core\uptime_monitor.vbs"
        Case "4"  : strTargetScript = strScriptPath & "\Core\safe_scheduler.vbs"
        Case "5"  : strTargetScript = strScriptPath & "\Network\printer_mapper.vbs"
        Case "6"  : strTargetScript = strScriptPath & "\Network\network_drive.vbs"
        Case "7"  : strTargetScript = strScriptPath & "\Network\wifi_config.vbs"
        Case "8"  : strTargetScript = strScriptPath & "\Maintenance\bulk_deployment.vbs"
        Case "9"  : strTargetScript = strScriptPath & "\Maintenance\cache_purger.VBS"
        Case "10" : strTargetScript = strScriptPath & "\Maintenance\process_killer.vbs"
        Case "11" : strTargetScript = strScriptPath & "\Maintenance\shortcut_deploy.vbs"
        Case Else
            MsgBox "Pilihan tidak valid! Silakan masukkan angka 0 sampai 11.", 48, "Office Supplies by Mr.Rm19"
    End Select

    If strTargetScript <> "" Then
        If objFSO.FileExists(strTargetScript) Then
            objShell.Run "wscript.exe """ & strTargetScript & """", 1, False
        Else
            MsgBox "File tidak ditemukan!" & vbCrLf & "Pastikan file berada di folder: " & strTargetScript, 16, "Office Supplies by Mr.Rm19"
        End If
    End If

Loop

Set objShell = Nothing
Set objFSO = Nothing