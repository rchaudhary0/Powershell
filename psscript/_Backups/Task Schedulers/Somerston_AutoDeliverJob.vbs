Option Explicit

' ==============================
' CONFIG
' ==============================

Dim Server, Database, Username, Password, StoredProcedure
Server          = "som-esh-uat-0\SQLEXPRESS"
Database        = "TradeBlotter"
Username        = "Som_API"
Password        = "Som_API@2025"
StoredProcedure = "dbo.TradeSettlement_Update_Auto"

' Build log folder and file path
Dim logFolder, logFileName, LOG_FILE_PATH
logFolder = "C:\TradeBlotter\PSScript\Logs"

Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")

' Create folder structure if missing
If Not fso.FolderExists("C:\TradeBlotter") Then fso.CreateFolder("C:\TradeBlotter")
If Not fso.FolderExists("C:\TradeBlotter\PSScript") Then fso.CreateFolder("C:\TradeBlotter\PSScript")
If Not fso.FolderExists(logFolder) Then fso.CreateFolder(logFolder)

' Create daily log file name
logFileName = "AutoSettled_" & Year(Now) & _
              Right("0" & Month(Now), 2) & _
              Right("0" & Day(Now), 2) & ".log"

LOG_FILE_PATH = logFolder & "\" & logFileName


Dim ConnectionString
ConnectionString = "Provider=SQLOLEDB;Data Source=" & Server & _
                   ";Initial Catalog=" & Database & _
                   ";User ID=" & Username & ";Password=" & Password & _
                   ";Trusted_Connection=No;"

' ==============================
' MAIN
' ==============================
Call LogMessage("=== Job started ===")

Dim conn, cmd
Set conn = CreateObject("ADODB.Connection")

On Error Resume Next
conn.Open ConnectionString

If Err.Number <> 0 Then
    Call LogMessage("Error connecting to SQL Server: " & Err.Number & " - " & Err.Description)
    Err.Clear
    Call Cleanup(conn, cmd)
    WScript.Quit 1
End If
On Error GoTo 0

Call LogMessage("Connected to SQL Server: " & Server)

Set cmd = CreateObject("ADODB.Command")
cmd.ActiveConnection = conn
cmd.CommandType = 4   ' adCmdStoredProc
cmd.CommandText = StoredProcedure

On Error Resume Next
cmd.Execute

If Err.Number <> 0 Then
    Call LogMessage("Error executing stored procedure '" & StoredProcedure & "': " & Err.Number & " - " & Err.Description)
    Err.Clear
    Call Cleanup(conn, cmd)
    WScript.Quit 2
Else
    Call LogMessage("Stored procedure executed successfully: " & StoredProcedure)
End If
On Error GoTo 0

Call Cleanup(conn, cmd)
WScript.Quit 0


' ==============================
' SUPPORTING SUBS/FUNCTIONS
' ==============================

Sub Cleanup(conn, cmd)
    On Error Resume Next

    If Not cmd Is Nothing Then
        Set cmd = Nothing
    End If

    If Not conn Is Nothing Then
        If conn.State = 1 Then
            conn.Close
            Call LogMessage("Connection closed.")
        End If
        Set conn = Nothing
    End If

    Call LogMessage("=== Job finished ===")
End Sub


Sub LogMessage(msg)
    Dim fsoLocal, logFile
    On Error Resume Next

    Set fsoLocal = CreateObject("Scripting.FileSystemObject")

    Set logFile = fsoLocal.OpenTextFile(LOG_FILE_PATH, 8, True) ' Append mode
    logFile.WriteLine Now & " - " & msg
    logFile.Close

    Set logFile = Nothing
    Set fsoLocal = Nothing
End Sub
