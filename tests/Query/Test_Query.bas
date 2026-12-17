Attribute VB_Name = "Test_Query"
'@IgnoreModule MultipleDeclarations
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
    '@Ignore VariableNotUsed
    Dim Qry As Query
    '@Ignore AssignmentNotUsed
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

'@TestMethod("From_Excel")
Private Sub From_Excel_Success()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Set Qry = New Query
    
    'Act:
    '@Ignore FunctionReturnValueDiscarded
    Qry.From_Excel ThisWorkbook.Path & "/test_data/QHC_AB_VALIDATION_END_CAL_ERCD_test-sheet-01.xlsx", 2
    
    'Assert:
    Assert.Succeed

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("From_Excel")
Private Sub From_Excel_Count()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query
    Set Qry = New Query
    
    Assert.AreEqual 6&, _
        Qry.From_Excel(ThisWorkbook.Path & "/test_data/QHC_AB_VALIDATION_END_CAL_ERCD_test-sheet-01.xlsx", 2) _
           .Count()

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("From_Excel")
Private Sub From_Excel_CorrectHeaders()
    On Error GoTo TestFail
    
    'Arrange:
    Dim Qry As Query, QRow As QueryRow
    Set Qry = New Query
    Set Qry = Qry.From_Excel(ThisWorkbook.Path & "/test_data/QHC_AB_VALIDATION_END_CAL_ERCD_test-sheet-01.xlsx", 2)
    Set QRow = Qry.Item(1)
    With QRow
        Assert.AreEqual 22&, .Count()
        Assert.AreEqual "Company", .Item(1)
        Assert.AreEqual "Name", .Item(2)
        Assert.AreEqual "Apply Data Protection", .Item(3)
        Assert.AreEqual "ID", .Item(4)
        Assert.AreEqual "Empl Record", .Item(5)
        Assert.AreEqual "Calendar Group", .Item(6)
        ' TODO: Assert the rest of the header values
    End With

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub


