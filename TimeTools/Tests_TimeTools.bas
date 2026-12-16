Attribute VB_Name = "Tests_TimeTools"
'@TestModule
'@Folder("Library.TimeTools.Tests")

Option Explicit
Option Private Module

Private Assert As Object
'@Ignore UseMeaningfulName
Private TT As TimeTools

'@ModuleInitialize
Private Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
    Set TT = New TimeTools
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    Set Assert = Nothing
    Set TT = Nothing
End Sub

'@TestMethod("Function")
Private Sub DateToPeriod()
    On Error GoTo TestFail
    
    Assert.AreEqual "01A", TT.DateToPeriod(#1/1/2020#)
    Assert.AreEqual "01A", TT.DateToPeriod(#1/15/2020#)
    Assert.AreEqual "01B", TT.DateToPeriod(#1/16/2020#)
    Assert.AreEqual "01B", TT.DateToPeriod(#1/31/2020#)
    Assert.AreEqual "02A", TT.DateToPeriod(#2/1/2020#)
    Assert.AreEqual "02A", TT.DateToPeriod(#2/15/2020#)
    Assert.AreEqual "02B", TT.DateToPeriod(#2/16/2020#)
    Assert.AreEqual "02B", TT.DateToPeriod(#2/28/2020#)
    Assert.AreEqual "03A", TT.DateToPeriod(#3/1/2020#)
    Assert.AreEqual "03A", TT.DateToPeriod(#3/15/2020#)
    Assert.AreEqual "03B", TT.DateToPeriod(#3/16/2020#)
    Assert.AreEqual "03B", TT.DateToPeriod(#3/30/2020#)
    Assert.AreEqual "04A", TT.DateToPeriod(#4/1/2020#)
    Assert.AreEqual "04A", TT.DateToPeriod(#4/15/2020#)
    Assert.AreEqual "04B", TT.DateToPeriod(#4/16/2020#)
    Assert.AreEqual "04B", TT.DateToPeriod(#4/30/2020#)
    Assert.AreEqual "05A", TT.DateToPeriod(#5/1/2020#)
    Assert.AreEqual "05A", TT.DateToPeriod(#5/15/2020#)
    Assert.AreEqual "05B", TT.DateToPeriod(#5/16/2020#)
    Assert.AreEqual "05B", TT.DateToPeriod(#5/30/2020#)
    
    ' TODO: Add 6-12
TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_SamePeriodButFutureYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #1/1/2020#
    CompareToDate = #1/1/2019#
    
    'Assert:
    Assert.AreEqual 1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_SamePeriodButPastYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #1/1/2019#
    CompareToDate = #1/1/2020#
    
    'Assert:
    Assert.AreEqual -1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_SameDate()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #1/1/2020#
    CompareToDate = #1/1/2020#
    
    'Assert:
    Assert.AreEqual 0, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_PastPeriodSameYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #1/1/2020#
    CompareToDate = #2/1/2020#
    
    'Assert:
    Assert.AreEqual -1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_FuturePeriodSameYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #2/1/2020#
    CompareToDate = #1/1/2020#
    
    'Assert:
    Assert.AreEqual 1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_ConsecutivePeriodPreviousYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #12/31/2019#
    CompareToDate = #1/1/2020#
    
    'Assert:
    Assert.AreEqual -1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("Function")
Private Sub ComparePayPeriod_ConsecutivePeriodNextYear()
    On Error GoTo TestFail
    
    'Arrange:
    Dim DateVal As Date
    Dim CompareToDate As Date
    DateVal = #1/1/2020#
    CompareToDate = #12/31/2019#
    
    'Assert:
    Assert.AreEqual 1, TT.ComparePayPeriod(DateVal, CompareToDate)

TestExit:
    '@Ignore UnhandledOnErrorResumeNext
    On Error Resume Next
    
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
    Resume TestExit
End Sub
