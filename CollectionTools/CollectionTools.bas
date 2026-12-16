Attribute VB_Name = "CollectionTools"
'@Folder("Library.CollectionTools")
Option Explicit

' https://excelmacromastery.com/
Public Function Exists(ByVal Coll As Collection, ByVal Key As String) As Boolean

    On Error GoTo EndFunction

    IsObject (Coll.Item(Key))
    
    Exists = True
EndFunction:
End Function


