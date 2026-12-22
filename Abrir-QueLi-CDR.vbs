Option Explicit
Dim fso, shell, folder, script, powershell, command, result
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
script = fso.BuildPath(folder, "QueLi-CDR.ps1")
powershell = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe"

If Not fso.FileExists(script) Or Not fso.FileExists(fso.BuildPath(folder, "Convertir.ps1")) Then
    MsgBox "Extrae todo el ZIP y abre la aplicacion desde la carpeta extraida.", vbExclamation, "QueLi CDR Converter"
    WScript.Quit 1
End If

command = Chr(34) & powershell & Chr(34) & " -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File " & Chr(34) & script & Chr(34)
On Error Resume Next
result = shell.Run(command, 0, True)
If Err.Number <> 0 Then
    MsgBox "Windows no pudo iniciar PowerShell. " & Err.Description, vbExclamation, "QueLi CDR Converter"
    WScript.Quit 1
End If
If result <> 0 Then
    MsgBox "La aplicacion no pudo iniciarse. En equipos administrados, consulta si Windows permite ejecutar scripts.", vbExclamation, "QueLi CDR Converter"
End If
WScript.Quit result
