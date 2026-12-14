' Connect to Windows Management Instrumention
Set objWMI = GetOBject("winmgmts:\\.\root\cimv2")

' Query all running processes
Set processes = objWMI.ExecQuery("SELECT * FROM Win32_process")

' Display process information
WScript.Echo "Currently Running Processes"
WScript.Echo string(80, "-")

For Each process In processes

	Wscript.Echo "Name: " & process.Name
	Wscript.Echo "PID: " & process.ProcessId
	Wscript.Echo "Parent PID: " & process.ParentProcessId
	Wscript.Echo "Executable: " & process.ExecutablePath

	Wscript.Echo String(80, "-")
Next
