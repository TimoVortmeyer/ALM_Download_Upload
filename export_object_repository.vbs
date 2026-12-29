Option Explicit

If WScript.Arguments.Count <> 3 Then
    WScript.Echo "Expected: source BDB, target XML, target TSR"
    WScript.Quit 2
End If

Dim repository
Set repository = CreateObject("Mercury.ObjectRepositoryUtil")
repository.ExportToXML WScript.Arguments(0), WScript.Arguments(1)
repository.ImportFromXML WScript.Arguments(1), WScript.Arguments(2)
WScript.Echo "EXPORT_COMPLETE"
