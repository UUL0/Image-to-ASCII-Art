Attribute VB_Name = "拖动转换"
Option Explicit
'计算机\HKEY_CLASSES_ROOT\MIME\Database\Content Type\image/png
'JPEGCLSID：{25336920-03F9-11cf-8FD0-00AA00686F13}
'png{25336920-03F9-11cf-8FD0-00AA00686F13}
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者
Dim x As Long, y As Long ', s As String
Dim 平均灰度 As Long, 彩色16进制符 As String, 缓存颜色进制符 As String  '<color=#66ccff>1</color>
Dim 行字符合并 As String
Dim BmpData As BitmapData
Dim 文件帧累计 As Long
Dim bitmap As Long, rc As RECTL
Dim data() As Long
Dim graphics As Long
Public 平均色计算开关 As Boolean
Dim 图片像素数量 As Long, 平均R数值 As Long, 平均G数值 As Long, 平均B数值 As Long
Dim 平均色输出 As Long
Dim 平均灰度2 As Long
Public 灰度2计算 As Boolean
Public bitmap大小 As Long
Public 彩色字符块 As String
Public 追加标签分行数 As Long
Dim 追加标签 As Boolean

Public Sub 拖放图像转换()
        追加标签 = False
        文件帧累计 = 1
        Dim 千星动画 As Boolean
        Dim 不含路径文件名 As String
        Dim 原图输出路径 As String
        Dim 临时路径  As String, 原始文件名 As String
        
        千星动画 = False
        If Form1.Check1(5).value = 1 Then 千星动画 = True '千星富文本动画用，文件单个存放，拖动批量转换，保留文件名
        
        If Not 千星动画 Then
            If 平均色计算开关 = False Then
                Open App.Path & "\" & App.EXEName & "拖放图转字_" & Replace(Date, "/", "-", 1, -1, vbBinaryCompare) & "[" & Replace(Time, ":", "：", 1, -1, vbBinaryCompare) & "]" & 当前文件序号 & ".txt" For Output As #3
            End If
        End If
专用循环:
If (Right(执行文件列表(当前文件序号), 3) <> "png") And (Right(执行文件列表(当前文件序号), 3) <> "jpg") Then GoTo 跳过:

            不含路径文件名 = Split(执行文件列表(当前文件序号), "\")(UBound(Split(执行文件列表(当前文件序号), "\")))
            原始文件名 = 不含路径文件名 & ".png" 'Split(执行文件列表(当前文件序号), "\")(UBound(Split(执行文件列表(当前文件序号), "\"))) & ".png"
            
            If 千星动画 Then
                    临时路径 = App.Path & "\" & App.EXEName & "_千星动画"
                    If Dir(临时路径, vbDirectory) = "" Then MkDir 临时路径
                    Open 临时路径 & "\" & Split(不含路径文件名, ".")(0) & ".txt" For Output As #3
            End If
            
            Form1.Text1(8).Text = 当前文件序号
            
            GdipCreateBitmapFromFile StrPtr(执行文件列表(当前文件序号)), bitmap
                
            
             If 平均色计算开关 = True Then '平均色计算输出到图片

                If Dir(App.Path & "\平均色输出", vbDirectory) = "" Then MkDir App.Path & "\平均色输出"
                If Dir(App.Path & "\平均色输出\原图输出", vbDirectory) = "" Then MkDir App.Path & "\平均色输出\原图输出"
                If Dir(App.Path & "\平均色输出\灰度模式", vbDirectory) = "" Then MkDir App.Path & "\平均色输出\灰度模式" '没有文件夹则创建
                If Dir(App.Path & "\平均色输出\灰度模式\原图输出", vbDirectory) = "" Then MkDir App.Path & "\平均色输出\灰度模式\原图输出"
                            
                原图输出路径 = App.Path & "\平均色输出\原图输出\" & 原始文件名
               Debug.Print SaveImageToPNG(bitmap, 原图输出路径)
               原图输出路径 = App.Path & "\平均色输出\灰度模式\原图输出\" & 原始文件名
               Debug.Print SaveImageToPNG(bitmap, 原图输出路径)
               
            End If
            
            GdipGetImageWidth bitmap, rc.Right
            GdipGetImageHeight bitmap, rc.Bottom
            高分辨率 = False
            bitmap大小 = rc.Right * rc.Bottom
             If bitmap大小 > 20000 Then 高分辨率 = True
             
            
            盒子像素大小 = Form1.Picture1(0).ScaleHeight / rc.Bottom
            ReDim data(rc.Right - 1, rc.Bottom - 1)
         
            
            With BmpData
                .Width = rc.Right
                .Height = rc.Bottom
         
                .PixelFormat = GpPixelFormat.PixelFormat32bppARGB
                .scan0 = VarPtr(data(0, 0))
                .stride = 4 * CLng(rc.Right)
            End With
            bitmap大小 = bitmap大小 + 20 '5 * 4

            GdipBitmapLockBits bitmap, rc, ImageLockModeUserInputBuf Or ImageLockModeWrite Or ImageLockModeRead, GpPixelFormat.PixelFormat32bppARGB, BmpData
            'GdipBitmapUnlockBits bitmap, BmpData '关闭映射,立即关闭好像也可以
        '    循环还原ARGB data(30, 21) '对当前颜色解析
        '    Debug.Print Hex(data(30, 21)) '16进制字符预览，AARRGGB
        '    Debug.Print StrReverse(Right(Hex(data(30, 21)), 6))   '取右边6位RGB 16进制字符,透明度暂时不需要，VB中变量需要把字符倒序一下
        '    Debug.Print 还原ARGB缓存.AlphaByte
        '    Debug.Print 还原ARGB缓存.RedByte
        '    Debug.Print 还原ARGB缓存.GreenByte
        '    Debug.Print 还原ARGB缓存.BlueByte
            
           '高分辨率出错
            平均R数值 = 0
            平均R数值 = 0
            平均R数值 = 0
            平均灰度2 = 0
           图片像素数量 = rc.Bottom * rc.Right '计算平均色用
           
            If 灰度模式 Or 灰度2计算 Then
                行字符合并 = 分辨率对应开头 'G教程界面是44"ao-"字符
                If (是否添加颜色 = True) And (专用播放文件输出 = True) Then
                    行字符合并 = "<color=#" & 添加黑白颜色值 & ">" & 行字符合并
                End If
                   For y = 0 To rc.Bottom - 1
                       For x = 0 To rc.Right - 1
                           If Not 高分辨率 Then Form1.Picture1(0).Line (x * 盒子像素大小, y * 盒子像素大小)-((x * 盒子像素大小) + 盒子像素大小, (y * 盒子像素大小) + 盒子像素大小), Val("&H" & StrReverse(Right(Hex(data(x, y)), 6))), BF
                           '灰度模式和彩色模式
                           '灰度模式时使用rgb的平均值
                           '彩色模式时使用标签控制每个字符的颜色
                           '灰度模式：
                           '循环还原ARGB data(x, y)  '对当前颜色解析
                           合并argblong.longval = data(x, y)
                            LSet 还原ARGB缓存 = 合并argblong
                            If 灰度2计算 = False Then
                                平均R数值 = 平均R数值 + 还原ARGB缓存.RedByte
                                平均G数值 = 平均G数值 + 还原ARGB缓存.GreenByte
                                平均B数值 = 平均B数值 + 还原ARGB缓存.BlueByte
                            End If
                            
                           平均灰度 = 还原ARGB缓存.RedByte 'byte计算时会溢出
                           平均灰度 = 平均灰度 + 还原ARGB缓存.GreenByte
                           平均灰度 = 平均灰度 + 还原ARGB缓存.BlueByte

                           平均灰度 = 平均灰度 / 3 '整除，得出平均值
                           
                           If 灰度2计算 = True Then 平均灰度2 = 平均灰度2 + 平均灰度
                           '彩色16进制符 = StrReverse(Right(Hex(data(x, y)), 6))
                           '灰度模式字符替换，0~255个字符或合并的字符串，用于不同像素宽度统一化
                           '彩色时需要考虑到字符画内容的边缘角度
                           If 平均色计算开关 = False Then 行字符合并 = 行字符合并 & Mid(灰度字符存, Fix(平均灰度 / 灰度系数) + 1, 1)  '灰度转换字符(平均灰度)


                       Next
                       'If 专用播放文件输出 = False Then 行字符合并 = 行字符合并 & Chr(10)
                       
                            If 专用播放文件输出 = False Then
                                If 平均色计算开关 = False Then Print #3, 行字符合并  '打印一行到文件
                                 行字符合并 = ""
                            End If
                   Next
                   If 平均色计算开关 = False Then
                        If 专用播放文件输出 = False Then
                            Print #3, "第" & 文件帧累计 & "帧||"
                             文件帧累计 = 文件帧累计 + 1
                         End If
                        If 专用播放文件输出 = True Then
                             If 是否添加颜色 = True Then
                                 行字符合并 = 行字符合并 & 分辨率对应结尾 & "</color>"
                             End If
                                 Print #3, 行字符合并 & 分辨率对应结尾 '打印一行到文件
                         End If
                    End If
            Else '彩色模式
                彩色16进制符 = ""
                缓存颜色进制符 = ""
                行字符合并 = 分辨率对应开头
                ReDim 缓存像素数据(rc.Bottom) As String
                    For y = 0 To rc.Bottom - 1
                            For x = 0 To rc.Right - 1
                                合并argblong.longval = data(x, y)
                                LSet 还原ARGB缓存 = 合并argblong
                                平均R数值 = 平均R数值 + 还原ARGB缓存.RedByte
                                平均G数值 = 平均G数值 + 还原ARGB缓存.GreenByte
                                平均B数值 = 平均B数值 + 还原ARGB缓存.BlueByte
                                If 平均色计算开关 = False Then 彩色16进制符 = Right(Hex(data(x, y)), 6) & format(Hex(还原ARGB缓存.AlphaByte), "00")  'StrReverse(Right(Hex(data(x, y)), 6))
                                If 平均色计算开关 = False Then Form1.Picture1(0).Line (x * 盒子像素大小, y * 盒子像素大小)-((x * 盒子像素大小) + 盒子像素大小, (y * 盒子像素大小) + 盒子像素大小), RGB(还原ARGB缓存.RedByte, 还原ARGB缓存.GreenByte, 还原ARGB缓存.BlueByte), BF
                                If data(x, y) = 0 Then 彩色16进制符 = "00000000" '透明像素是0

                                'data(x, y) = &HFF66CCFF'修改像素颜色,格式AARRGGBB
                                If 平均色计算开关 = False Then
                                            If 行字符合并 = 分辨率对应开头 Then '第一次标签添加
                                                '行字符合并 = 行字符合并 & "<color=#" & 彩色16进制符 & ">" & 彩色字符块
                                                行字符合并 = "<color=#" & 彩色16进制符 & ">" & 彩色字符块
                                            Else
                                                '行字符合并 = 行字符合并 & "<color=#" & 彩色16进制符 & ">o" & "</color>"    '灰度转换字符(平均灰度)
                                                        If 缓存颜色进制符 <> 彩色16进制符 Then '颜色和上次不一样，则追加结束标志符，然后添加新颜色
                                                            行字符合并 = 行字符合并 & "</color>" & "<color=#" & 彩色16进制符 & ">" & 彩色字符块
                                                        Else '和上次颜色一样
                                                            行字符合并 = 行字符合并 & 彩色字符块
                                                        End If
                                            End If
                                        缓存颜色进制符 = 彩色16进制符 '用于相同像素减少标签数量
                                End If
                            Next
                            If 追加标签分行数 = 0 Then
                                缓存像素数据(y) = 行字符合并
                                行字符合并 = ""
                                追加标签 = False
                            Else
                                If ((y + 1) Mod 追加标签分行数) = 0 Then '每N行像素需要追加</color>
                                        行字符合并 = 行字符合并 & "</color>"
                                        缓存像素数据(y) = 行字符合并
                                        行字符合并 = 分辨率对应开头
                                        追加标签 = True
                                    Else
                                        缓存像素数据(y) = 行字符合并
                                        行字符合并 = ""
                                        追加标签 = False
                                End If
                            End If

                            
                    Next
                    If 平均色计算开关 = False Then
                        '行字符合并 = 行字符合并 & "</color>"
                        'Print #3, 行字符合并 & 分辨率对应结尾  '打印一行到文件
                        If Not 追加标签 Then
                            缓存像素数据(rc.Bottom) = "</color>" '& 分辨率对应结尾
                        End If
                        Print #3, Join(缓存像素数据, vbCrLf) '打印一行到文件
                    End If
            End If
            
            平均R数值 = 平均R数值 / 图片像素数量
            平均G数值 = 平均G数值 / 图片像素数量
            平均B数值 = 平均B数值 / 图片像素数量
            平均灰度2 = 平均灰度2 / 图片像素数量
            平均色输出 = ARGB(255, CByte(平均R数值), CByte(平均G数值), CByte(平均B数值))
            平均灰度 = 平均R数值 'byte计算时会溢出
            平均灰度 = 平均灰度 + 平均G数值
            平均灰度 = 平均灰度 + 平均B数值
            平均灰度 = 平均灰度 / 3 '整除，得出平均值
             If 灰度2计算 = True Then
                平均灰度 = 平均灰度2
            End If
            
            If 平均色计算开关 = True Then '平均色计算输出到图片
                     If 灰度模式 Or 灰度2计算 Then
                            Name App.Path & "\平均色输出\灰度模式\原图输出\" & 原始文件名 As App.Path & "\平均色输出\灰度模式\原图输出\" & 平均灰度 & "_灰度；" & 原始文件名
                            临时路径 = App.Path & "\平均色输出\灰度模式\" & 平均灰度 & "_灰度；" & 原始文件名
                        Else
                            Name App.Path & "\平均色输出\原图输出\" & 原始文件名 As App.Path & "\平均色输出\原图输出\" & 平均色输出 & "_ARGB：" & Hex(平均色输出) & 原始文件名
                            临时路径 = App.Path & "\平均色输出\" & 平均色输出 & "_ARGB：" & Hex(平均色输出) & "；" & 原始文件名
                     End If
                    
                    Debug.Print 临时路径
            End If
            
            平均灰度 = ARGB(255, CByte(平均灰度), CByte(平均灰度), CByte(平均灰度))
            
            If 灰度模式 Or 灰度2计算 Then
                 For y = 0 To rc.Bottom - 1
                        For x = 0 To rc.Right - 1
                                data(x, y) = 平均灰度
                        Next
                    Next
            Else
                    For y = 0 To rc.Bottom - 1
                        For x = 0 To rc.Right - 1
                                data(x, y) = 平均色输出
                        Next
                    Next
            End If
    
            GdipBitmapUnlockBits bitmap, BmpData '关闭映射
        
         If 平均色计算开关 = True Then '平均色计算输出到图片
            
            'GdipSaveImageToStream
            'Debug.Print Hex(GetImageEncoderClsid(Png).Data1), Hex(GetImageEncoderClsid(Png).Data2), Hex(GetImageEncoderClsid(Png).Data3), Hex(GetImageEncoderClsid(Png).Data4(0))
            
            Debug.Print SaveImageToPNG(bitmap, 临时路径)
         End If
         
            GdipCreateFromHDC Form1.hdc, graphics '创建窗口画板对象
            GdipDrawImageRectI graphics, bitmap, 0, 0, rc.Right, rc.Bottom  '绘图
            GdipDeleteGraphics graphics '删除画板对象
         
            GdipDisposeImage bitmap '释放位图
            DoEvents
            
        If 千星动画 Then
            Close #3 '关闭输出
        End If
跳过:
                当前文件序号 = 当前文件序号 + 1
                If 当前文件序号 <= UBound(执行文件列表) Then
                    GoTo 专用循环:
                End If

        If Not 千星动画 Then Close #3 '关闭输出
            
End Sub
