Set oShell = CreateObject("WScript.Shell")
Set oFSO   = CreateObject("Scripting.FileSystemObject")

strDir = oFSO.GetParentFolderName(WScript.ScriptFullName)

' Start Streamlit silently (window style 0 = hidden)
oShell.Run "cmd /c cd /d """ & strDir & """ && streamlit run app.py --server.headless true --browser.gatherUsageStats false", 0, False

' Wait for server to start, then open browser
WScript.Sleep 4000
oShell.Run "http://localhost:8501"
