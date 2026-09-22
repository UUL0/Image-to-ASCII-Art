Attribute VB_Name = "图像绘制"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者
Dim BmpData As BitmapData
Dim 文件帧累计 As Long
Dim bitmap As Long, rc As RECTL
Dim data() As Long
Dim graphics As Long


Public Sub 绘制图像(ByRef 图像路径 As String)
    On Error Resume Next
    GdipCreateBitmapFromFile StrPtr(图像路径), bitmap
    GdipGetImageWidth bitmap, rc.Right '取图像大小，宽高
    GdipGetImageHeight bitmap, rc.Bottom
    
    
    GdipCreateFromHDC Form2.hdc, graphics '从窗体场景创建画板
    
    GdipDrawImageRectI graphics, bitmap, 0, 0, Form2.ScaleWidth / 15, Form2.ScaleHeight / 15 '画图
    
    GdipDeleteGraphics graphics '释放画板
    GdipDisposeImage bitmap '释放图像
End Sub
