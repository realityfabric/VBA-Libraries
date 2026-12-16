VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TimeTools"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'@Folder("Library.TimeTools")

'@Description("Return the number of seconds since Midnight, January 1, 1970.")
Public Function TimestampNow() As LongLong
Attribute TimestampNow.VB_Description = "Return the number of seconds since Midnight, January 1, 1970."
    TimestampNow = DateDiff("s", "1/1/1970 00:00:00", Now)
End Function

'@Description("Return the number of seconds since Midnight, January 1, 1970, as a string.")
'@Ignore ProcedureNotUsed
Public Function TimeStampNowStr() As String
Attribute TimeStampNowStr.VB_Description = "Return the number of seconds since Midnight, January 1, 1970, as a string."
    TimeStampNowStr = Str$(TimestampNow())
End Function

'@Description("Return Pay Period code.")
Public Function DateToPeriod(ByVal DateVal As Date) As String
Attribute DateToPeriod.VB_Description = "Return Pay Period code."
    Dim MonthVal As String
    Dim ABVal As String
    MonthVal = Format$(Month(DateVal), "00")
    If Day(DateVal) <= 15 Then
        ABVal = "A"
    Else
        ABVal = "B"
    End If
    
    DateToPeriod = MonthVal & ABVal
End Function

'@Description("If same Pay Period return 0, if past return -1, if future return 1.")
'@Ignore IntegerDataType
Public Function ComparePayPeriod(ByVal DateVal As Date, ByVal CompareToDate As Date) As Integer
Attribute ComparePayPeriod.VB_Description = "If same Pay Period return 0, if past return -1, if future return 1."
    If Year(DateVal) < Year(CompareToDate) Then
        ComparePayPeriod = -1
    ElseIf Year(DateVal) > Year(CompareToDate) Then
        ComparePayPeriod = 1
    ElseIf DateToPeriod(DateVal) < DateToPeriod(CompareToDate) Then
        ComparePayPeriod = -1
    ElseIf DateToPeriod(DateVal) > DateToPeriod(CompareToDate) Then
        ComparePayPeriod = 1
    Else
        ComparePayPeriod = 0
    End If
End Function
