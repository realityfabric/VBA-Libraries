VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "QueryRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("Library.Query")
Option Explicit

' QueryRow is meant to hold an arbitrary number of fields from an arbitrary query
' The Fields Collection uses field names as the Key for a given element
' Fields cannot contain an Object.

Private Type TQueryRow
    Fields As Collection
End Type
Private this As TQueryRow

Private Sub Class_Initialize()
    Set this.Fields = New Collection
End Sub

'@Description("Add an element for a given Key. Wrapper for Collection.Add().")
Public Sub Add(ByRef Key As String, ByVal Value As Variant, Optional ByVal AllowDuplicateKeys As Boolean = False)
Attribute Add.VB_Description = "Add an element for a given Key. Wrapper for Collection.Add()."
    ' TODO: Implement Before and After parameters
    If KeyExists(Key) And AllowDuplicateKeys Then Key = Key & "+"
    this.Fields.Add Value, Key
End Sub

'@Description("Remove the element for a given Key and add a new element with the same key.")
Public Sub Update(ByVal Key As String, ByVal Value As Variant)
Attribute Update.VB_Description = "Remove the element for a given Key and add a new element with the same key."
    Remove Key
    Add Key, Value
End Sub

'@Description("Remove an element at a given Index or with a given Key. Wrapper for Collection.Remove().")
Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Remove an element at a given Index or with a given Key. Wrapper for Collection.Remove()."
    this.Fields.Remove Index
End Sub

'@Description("Wrapper for Collection.Count().")
Public Function Count() As Long
Attribute Count.VB_Description = "Wrapper for Collection.Count()."
    Count = this.Fields.Count()
End Function

'@Description("Wrapper for Collection.Item().")
Public Function Item(ByVal Index As Variant) As Variant
Attribute Item.VB_Description = "Wrapper for Collection.Item()."
    Item = this.Fields.Item(Index)
End Function

'@Description("Return True if the given Key already exists, otherwise return False.")
Public Function KeyExists(ByVal Key As String) As Boolean
Attribute KeyExists.VB_Description = "Return True if the given Key already exists, otherwise return False."
    KeyExists = CollectionTools.Exists(this.Fields, Key)
End Function
