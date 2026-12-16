Attribute VB_Name = "Test_Query"
'@TestModule
'@Folder("Library.Query.Tests")

Option Explicit
Option Private Module

Private Assert As Object

'@ModuleInitialize
Private Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    Set Assert = Nothing
End Sub

'@TestMethod("Init")
Private Sub New_Query()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Set Qry = New Query
    Assert.Succeed

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Collection.Add")
Private Sub Add_EmptyQueryRow_NoKey()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Dim Row As QueryRow
    Set Qry = New Query
    Set Row = New QueryRow
    
    Qry.Add Row
    
    Assert.Succeed

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Collection.Add")
Private Sub Add_QueryRow_NoKey()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Dim Row As QueryRow
    Set Qry = New Query
    Set Row = New QueryRow
    
    Row.Add "TestKey", "TestVal"
    
    Qry.Add Row
    
    Assert.Succeed

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Collection.Remove")
Private Sub Remove_QueryRow_NoKey()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Dim Row As QueryRow
    Set Qry = New Query
    Set Row = New QueryRow
    
    Row.Add "TestKey", "TestVal"
    Qry.Add Row
    Assert.AreEqual 1&, Qry.Count()
    Qry.Remove 1
    Assert.AreEqual 0&, Qry.Count()

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub
