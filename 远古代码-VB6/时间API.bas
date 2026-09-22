Attribute VB_Name = "时间API"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者
Public Declare Function QueryPerformanceFrequency Lib "kernel32.dll" (lpFrequency As Double) As Long '计时器的频率，以每秒计数为单位
Public Declare Function QueryPerformanceCounter Lib "kernel32.dll" (lpPerformanceCount As Double) As Long '计时器，频率<1us

Public 微秒存储 As Double, 微秒实时 As Double, 计时器频率 As Double
Dim m储  As Double, m实 As Double

Public Sub sleepx(ByRef 毫秒 As Double)
    QueryPerformanceCounter m储
寻:
    
    DoEvents
    QueryPerformanceCounter m实
    If ((m实 - m储) / 计时器频率 * 1000) < 毫秒 Then GoTo 寻:
End Sub
