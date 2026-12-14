' Connect to Windows Management Instrumention
Set objWMI = GetOBject("winmgmts:\\.\root\cimv2")

' Create Windows shell object
Set shell = CreateObject("wscript.shell")

' Query all running processes
Set processes = objWMI.ExecQuery("SELECT * FROM Win32_process")

' Display process information
WScript.Echo "Currently Running Processes"
WScript.Echo string(80, "-")

For Each process In processes

        ' Reset hash for every process
        hash = "unavailable"

        Wscript.Echo "Name: " & process.Name
        Wscript.Echo "PID: " & process.ProcessId
        Wscript.Echo "Parent PID: " & process.ParentProcessId
        Wscript.Echo "Executable: " & process.ExecutablePath

        Wscript.Echo String(80, "-")

        ' return sha256 file hashes

        ' Check whether the executable path exists
        If Not IsNull(process.ExecutablePath) Then

                If process.ExecutablePath <> "" Then

                        ' Build PowerShell command
                        command = "powershell.exe -NoProfile -NonInteractive -Command " & _
                                """try { (Get-FileHash -LiteralPath '" & _
                                Replace(process.ExecutablePath, "'", "''") & _
                                "' -Algorithm SHA256 -ErrorAction Stop).Hash } " & _
                                "catch {'Unavailable' }"""

                        ' Execute PowerShell
                        Set result = shell.Exec(command)

                        ' Read hash output
                        hash = Trim(result.StdOut.ReadAll())

                        ' Handle empty output
                        If hash = "" Then
                                hash = "Unavailable"
                        End If

                End If
        End If

        ' Display hash
        WScript.Echo "SHA-256: " & hash
        WScript.Echo String(80, "-")
Next
