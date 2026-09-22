Attribute VB_Name = "RGB转换"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者
Public Type CByteV2
    BlueByte  As Byte
    GreenByte As Byte
    RedByte   As Byte
    AlphaByte As Byte
End Type

Public 存值argb As COLORBYTES, 合并argblong As COLORLONG
Public 还原ARGB缓存 As COLORBYTES

Public 还原ARGBV2 As CByteV2

Public Function ARGB(ByRef a As Byte, ByRef r As Byte, ByRef g As Byte, ByRef b As Byte) As Long
    存值argb.AlphaByte = a '赋值
    存值argb.RedByte = r
    存值argb.GreenByte = g
    存值argb.BlueByte = b
    LSet 合并argblong = 存值argb '复制
    ARGB = 合并argblong.longval '赋值
End Function

Public Function 还原ARGB(ByRef ARGB值 As Long) As COLORBYTES
    合并argblong.longval = ARGB值
    LSet 存值argb = 合并argblong
    还原ARGB = 存值argb
End Function

Public Sub 循环还原ARGB(ByRef ARGB值 As Long)
    '调用后，A\R\G\B的值从缓存变量中取得
    合并argblong.longval = ARGB值
    LSet 还原ARGB缓存 = 合并argblong
End Sub

