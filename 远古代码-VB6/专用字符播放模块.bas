Attribute VB_Name = "专用字符播放模块"
Option Explicit

'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者

Public 专用可播放字符路径 As String
Public 专用字符播放() As String

Public 灰度模式 As Boolean, 专用播放文件输出 As Boolean
Public 图像编号起始 As Long, 图像编号结束 As Long
Public 图像文件夹 As String, 图像前缀名 As String, 图像格式 As String
Public 播放控制键 As Long, 检测播放键 As Integer, 检测CtrlA As Integer
Public 帧播放位置 As Long
Public 自动模式 As Boolean
Public 默认灰度字符 As String
Public 灰度字符存 As String, 灰度转换字符(257) As String, 存灰度字符缓存() As String
Public 图片编号选择 As Long
Public 图片编号格式化 As String
Public 格式编号 As Boolean, 格式位数 As Long
Public 灰度系数 As Single
Public 播放帧率 As Integer, 帧延时 As Double
Public 文件帧累计 As Long
Public 专用播放模式 As Integer '0关闭,1专用,普通

Public 盒子像素大小 As Long
Public 标记中断 As Integer
Public 高分辨率 As Boolean

Public 批量转换 As Boolean '如果不是则拖动图片立即转换
Public 分辨率对应开头 As String, 分辨率对应结尾 As String
Public 是否添加颜色 As Boolean, 添加黑白颜色值 As String
Public 预览原画 As Boolean

Public Sub 模块初始()
    驱动序号 = GetMessageExtraInfo
    '"$@B%8&WM#*oahkbdpqwmZO0QLCJUYXzcvunxrjft/\|()1{}[]?-_+~<>i!lI;:,\"^`'."
    
    'Dim 时 As Long '灰度转字符，字母字符最宽字符数是66，小数点.最大字符是79，大写字符只有25个，高度最高是36行
    '对于像素平均化则是取66像素，小数点补齐
    默认灰度字符 = "_a"
    '"                                                                                                                               aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"
    Form1.Text1(7).Text = 默认灰度字符
    灰度系数 = 256 / Len(默认灰度字符)
    
    是否添加颜色 = True
    添加黑白颜色值 = "ffffff"
    Form1.Text1(0).Text = App.Path & "\" & "图像字符画测试文件夹\"
    转换参数刷新
    播放控制键 = Form1.Text1(4).Text
    播放参数刷新
End Sub
Public Sub 转换参数刷新()
    Dim 时 As Long
    灰度字符存 = Form1.Text1(7).Text
    批量转换 = Form1.Option1(6).value
'    For 时 = 0 To 257
'        灰度转换字符(时) = Mid(灰度字符存, 时 + 1, 1)
'    Next
    
    灰度系数 = 256 / Len(灰度字符存)
    灰度模式 = Form1.Option1(0).value
    灰度2计算 = Form1.Option1(10).value
    专用播放文件输出 = Form1.Option1(2).value
    
    图像文件夹 = Form1.Text1(0).Text
    
    图像编号起始 = Val(Form1.Text1(1).Text)
    图像编号结束 = Val(Form1.Text1(2).Text)
    图片编号选择 = 图像编号起始
    图像前缀名 = Form1.Text1(3).Text
    图像格式 = Form1.Combo1(0).Text
    格式位数 = Len(图像编号结束)
    格式编号 = False
    If 专用播放文件输出 = True Then
        分辨率对应开头 = " " '" -------------------------------------------------"
        分辨率对应结尾 = " " '"-------------------------------------------------"
    Else
        分辨率对应开头 = "" '" -------------------------------------------------"
        分辨率对应结尾 = "" '"-------------------------------------------------"
    End If
    If Form1.Check1(0).value = 1 Then 格式编号 = True
    If Right(图像文件夹, 1) <> "\" Then 图像文件夹 = 图像文件夹 & "\"
End Sub

Public Sub 播放参数刷新()
    自动模式 = Form1.Option1(4).value
    帧播放位置 = Form1.Text1(6).Text
    专用可播放字符路径 = Form1.Text1(5).Text
    播放帧率 = Val(Form1.Text1(9).Text)
    帧延时 = 1000 / 播放帧率
End Sub
Public Function 格式化32位二进制(ByVal 二进制字符串 As String, Optional ByVal 位长 As Long = 32, Optional ByVal 分段位数 As Long = 4, Optional ByVal 分段符 As String = " ") As String
    Dim 时 As Long
    二进制字符串 = Replace(二进制字符串, " ", "", 1, -1, vbBinaryCompare) '删除空格字符
    二进制字符串 = Replace(二进制字符串, vbCrLf, "", 1, -1, vbBinaryCompare) '删除换行字符
    If Len(二进制字符串) > 位长 Then 二进制字符串 = left(二进制字符串, 位长) '大于32位取左边32位数
    If Len(二进制字符串) < 位长 Then 二进制字符串 = left("00000000000000000000000000000000", (位长 - Len(二进制字符串))) & 二进制字符串 '小于32位在前面补0‘不用Format，因为Format可能是有BUG
    时 = 0
    格式化32位二进制 = ""
转:
    时 = 时 + 1
'        If Mid(二进制字符串, 时, 1) = 0 Then
'                格式化32位二进制 = 格式化32位二进制 & "0"
'            Else
'                格式化32位二进制 = 格式化32位二进制 & "1"
'        End If
        格式化32位二进制 = 格式化32位二进制 & Mid(二进制字符串, 时, 1)
    If 时 < Len(二进制字符串) Then GoTo 转:
        二进制字符串 = 格式化32位二进制
        时 = 1
        格式化32位二进制 = ""
起:
        格式化32位二进制 = 格式化32位二进制 & Mid(二进制字符串, 时, 分段位数) & 分段符
    时 = 时 + 分段位数
    If 时 < 位长 + 1 Then GoTo 起:
End Function
