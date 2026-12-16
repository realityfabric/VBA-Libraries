VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Query"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("Library.Query")
Option Explicit

Private Type TQuery
    Name As String
    Rows As Collection ' Collection of QueryRow objects
End Type
Private this As TQuery

'@Description("Runs automatically on instantiation. Initializes the instance.")
Private Sub Class_Initialize()
Attribute Class_Initialize.VB_Description = "Runs automatically on instantiation. Initializes the instance."
    this.Name = vbNullString
    Set this.Rows = New Collection
End Sub

'@Description("Get the Name property.")
Public Property Get Name() As String
Attribute Name.VB_Description = "Get the Name property."
    Name = this.Name
End Property

'@Description("Update the Name property.")
Public Property Let Name(ByVal Value As String)
Attribute Name.VB_Description = "Update the Name property."
    this.Name = Value
End Property

'@Description("Add a QueryRow object to the Rows collection. Wrapper for the Collection.Add() method.")
Public Sub Add(ByVal Row As QueryRow, Optional ByVal Key As String = vbNullString)
Attribute Add.VB_Description = "Add a QueryRow object to the Rows collection. Wrapper for the Collection.Add() method."
    If Key = vbNullString Then
        this.Rows.Add Row
    Else
        this.Rows.Add Row, Key
    End If
End Sub

'@Description("Remove a QueryRow object from the Rows collection. Wrapper for the Collection.Remove() method.")
Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Remove a QueryRow object from the Rows collection. Wrapper for the Collection.Remove() method."
    this.Rows.Remove (Index)
End Sub

'@Description("Return the number of QueryRow objects in the Rows collection. Wrapper for the Collection.Count() method.")
Public Function Count() As Long
Attribute Count.VB_Description = "Return the number of QueryRow objects in the Rows collection. Wrapper for the Collection.Count() method."
    Count = this.Rows.Count()
End Function

'@Description("Return a QueryRow object at the given Index. Wrapper for the Collection.Item() method.")
Public Function Item(ByVal Index As Variant) As QueryRow
Attribute Item.VB_Description = "Return a QueryRow object at the given Index. Wrapper for the Collection.Item() method."
    Set Item = this.Rows.Item(Index)
End Function

'@Description("Returns True if the given Key exists in the Rows collection.")
Public Function KeyExists(ByVal Key As String) As Boolean
Attribute KeyExists.VB_Description = "Returns True if the given Key exists in the Rows collection."
    KeyExists = CollectionTools.Exists(this.Rows, Key)
End Function
