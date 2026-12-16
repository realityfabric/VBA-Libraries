Attribute VB_Name = "Test_QueryRow"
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
Private Sub New_QueryRow()
    On Error GoTo TestFail
    
    '@Ignore VariableNotUsed
    Dim Row As QueryRow
    '@Ignore AssignmentNotUsed
    Set Row = New QueryRow
    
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
Private Sub Add_KeyWithoutWhitespace_StringValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "KeyTest", "ValueTest"
    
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
Private Sub Add_KeyWithoutWhitespace_LongValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "KeyTest", 1&
    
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
Private Sub Add_KeyWithWhitespace_StringValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "Key Test", "Test Value"
    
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
Private Sub Remove_KeyWithWhitespace_StringValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "Key Test", "Test Value"
    Assert.AreEqual 1&, Row.Count()
    Row.Remove "Key Test"
    Assert.AreEqual 0&, Row.Count()

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Collection.Item")
Private Sub Item_KeyWithoutWhitespace_StringValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "KeyTest", "TestValue"
    Assert.AreEqual "TestValue", Row.Item("KeyTest")

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub


'@TestMethod("Collection.Item")
Private Sub Item_KeyWithWhitespace_StringValue()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "Key Test", "Test Value"
    Assert.AreEqual "Test Value", Row.Item("Key Test")

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Collection.Item")
Private Sub Item_KeyWithWhitespace_StringValue_ByIndex()
    On Error GoTo TestFail
    
    Dim Row As QueryRow
    Set Row = New QueryRow
    
    Row.Add "Key Test", "Test Value"
    Assert.AreEqual "Test Value", Row.Item(1)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub
