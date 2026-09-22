Attribute VB_Name = "控制按键和检测相关"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者
Public Declare Function GetAsyncKeyState Lib "user32" (ByVal VKey As Long) As Integer         'as Integer，该函数是侦测按键硬件中断，已按过0位设置1，按下则第15bit位设置1，否则0

Public Declare Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)
Public Declare Function GetMessageExtraInfo Lib "user32" () As Long
'Public Declare Function MapVirtualKey Lib "user32" Alias "MapVirtualKeyA" (ByVal wCode As Long, ByVal wMapType As Long) As Long

Public 驱动序号 As Long


'扫描码=MapVirtualKey(键值,0)
'Ctrl：162，29
'A：65，30
'V：86，47
'keybd_event 键值, 扫描码, 0, 驱动序号
'keybd_event 键值, 扫描码, 2, 驱动序号
