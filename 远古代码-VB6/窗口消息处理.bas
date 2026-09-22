Attribute VB_Name = "窗口消息处理"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者

Public Const WM_SIZE = &H5&
Public Const WM_USER = &H400&
Public Const WM_SETREDRAW = &HB& '设置窗口是否能重画
Public Const WM_PAINT = &HF& '要求一个窗口重画自己
Public Const WM_QUERYOPEN = &H13& '当用户窗口恢复以前的大小位置时，把此消息发送给某个图标
Public Const WM_ERASEBKGND = &H14& '当窗口背景必须被擦除时（例在窗口改变大小时）
Public Const WM_ENDSESSION = &H16& '当系统进程发出WM_QUERYENDSESSION消息后,此消息发送给应用程序,通知它对话是否结束
Public Const WM_TIMECHANGE = &H1E& '当系统的时间变化时发送此消息给所有顶级窗口
Public Const WM_MOUSEACTIVATE = &H21&  '当光标在某个非激活的窗口中而用户正按着鼠标的某个键发送此消息给当前窗口
Public Const WM_QUEUESYNC = &H23&  '此消息由基于计算机的训练程序发送，通过WH_JOURNALPALYBACK的hook程序分离出用户输入消息
Public Const WM_GETMINMAXINFO = &H24&  '此消息发送给窗口当它将要改变大小或位置
Public Const WM_PAINTICON = &H26&  '发送给最小化窗口当它图标将要被重画
Public Const WM_ICONERASEBKGND = &H27&  '此消息发送给某个最小化窗口，仅当它在画图标前它的背景必须被重画
Public Const WM_NEXTDLGCTL = &H28&  '发送此消息给一个对话框程序去更改焦点位置
Public Const WM_DRAWITEM = &H2B&  ' 当button，combobox，listbox，menu的可视外观改变时发送此消息给这些控件的所有者
Public Const WM_WINDOWPOSCHANGING = &H46&  '发送此消息给那个窗口的大小和位置将要被改变时，来调用setwindowpos函数或其它窗口管理函数
Public Const WM_WINDOWPOSCHANGED = &H47& '发送此消息给那个窗口的大小和位置已经被改变时，来调用setwindowpos函数或其它窗口管理函数
Public Const WM_POWER = &H48&  '（适用于16位的windows）当系统将要进入暂停状态时发送此消息
Public Const WM_COPYDATA = &H4A&  '当一个应用程序传递数据给另一个应用程序时发送此消息
Public Const WM_CANCELJOURNAL = &H4B&  '当某个用户取消程序日志激活状态，提交此消息给程序
Public Const WM_NOTIFY = &H4E& '当某个控件的某个事件已经发生或这个控件需要得到一些信息时，发送此消息给它的父窗口
Public Const WM_HELP = &H53& '此消息显示用户按下了F1，如果某个菜单是激活的，就发送此消息个此窗口关联的菜单，否则就发送给有焦点的窗口，如果当前都没有焦点，就把此消息发送给当前激活的窗口
Public Const WM_USERCHANGED = &H54& '当用户已经登入或退出后发送此消息给所有的窗口，当用户登入或退出时系统更新用户的具体设置信息，在用户更新设置时系统马上发送此消息
Public Const WM_NOTIFYFORMAT = &H55& '公用控件，自定义控件和他们的父窗口通过此消息来判断控件是使用ANSI还是UNICODE结构在WM_NOTIFY消息，使用此控件能使某个控件与它的父控件之间进行相互通信
Public Const WM_CONTEXTMENU = &H7B& '
Public Const WM_STYLECHANGING = &H7C& '当调用SETWINDOWLONG函数将要改变一个或多个 窗口的风格时发送此消息给那个窗口
Public Const WM_STYLECHANGED = &H7D& '当调用SETWINDOWLONG函数一个或多个 窗口的风格后发送此消息给那个窗口
Public Const WM_DISPLAYCHANGE = &H7E&  '当显示器的分辨率改变后发送此消息给所有的窗口
Public Const WM_NCDESTROY = &H82&  '此消息通知某个窗口，非客户区正在销毁
Public Const WM_NCCALCSIZE = &H83&  '当某个窗口的客户区域必须被核算时发送此消息
Public Const WM_NCHITTEST = &H84&  '移动鼠标，按住或释放鼠标时发生
Public Const WM_NCPAINT = &H85& '程序发送此消息给某个窗口当它（窗口）的框架必须被绘制时
Public Const WM_NCACTIVATE = &H86&  '此消息发送给某个窗口 仅当它的非客户区需要被改变来显示是激活还是非激活状态
Public Const WM_GETDLGCODE = &H87&   '发送此消息给某个与对话框程序关联的控件，widdows控制方位键和TAB键使输入进入此控件,通过响应WM_GETDLGCODE消息，应用程序可以把他当成一个特殊的输入控件并能处理它
Public Const WM_NCMOUSEMOVE = &HA0&   '当光标在一个窗口的非客户区内移动时发送此消息给这个窗口 //非客户区为：窗体的标题栏及窗的边框体
Public Const WM_NCLBUTTONDOWN = &HA1&  '当光标在一个窗口的非客户区同时按下鼠标左键时提交此消息
Public Const WM_NCLBUTTONUP = &HA2&  '当用户释放鼠标左键同时光标某个窗口在非客户区十发送此消息
Public Const WM_NCLBUTTONDBLCLK = &HA3&  '当用户双击鼠标左键同时光标某个窗口在非客户区十发送此消息
Public Const WM_NCRBUTTONDOWN = &HA4& '当用户按下鼠标右键同时光标又在窗口的非客户区时发送此消息
Public Const WM_NCRBUTTONUP = &HA5& '当用户释放鼠标右键同时光标又在窗口的非客户区时发送此消息
Public Const WM_NCRBUTTONDBLCLK = &HA6&  '当用户双击鼠标右键同时光标某个窗口在非客户区十发送此消息
Public Const WM_NCMBUTTONDOWN = &HA7& '当用户按下鼠标中键同时光标又在窗口的非客户区时发送此消息
Public Const WM_NCMBUTTONUP = &HA8& '当用户释放鼠标中键同时光标又在窗口的非客户区时发送此消息
Public Const WM_NCMBUTTONDBLCLK = &HA9&  '当用户双击鼠标中键同时光标又在窗口的
Public Const WM_CAPTURECHANGED = 533 '发送此消息给窗口当它失去捕获的鼠标时
Public Const WM_COPY = &H301&  '程序发送此消息给一个编辑框或combobox来复制当前选择的文本到剪贴板
Public Const WM_PASTE = &H302& '程序发送此消息给editcontrol或combobox从剪贴板中得到数据
Public Const WM_EXITSIZEMOVE = &H232& '退出窗口大小改变
Public Const WM_ENTERSIZEMOVE = &H231& '开始窗口大小改变
Public Const WM_SYSCOMMAND = &H112&
Public Const SC_MAXIMIZE = &HF030& '使窗口最大化
Public Const SC_MINIMIZE = &HF020& '使窗口最小化
Public Const SC_MOVE = &HF010& '移动窗口
Public Const SC_RESTORE = &HF120&  '将窗口还原到正常位置和大小
Public Const SC_SIZE = &HF000& '调整窗户尺寸
Public Const SC_CLOSE = &HF060&     '关闭窗口

Public Const SC_CONTEXTHELP = &HF180&  '使用指针将光标更改为问号。如果用户随后在对话框中单击一个控件，则该控件将收到WM_Help消息
Public Const SC_DEFAULT = &HF160&  '选择默认项；用户双击“窗口”菜单
Public Const SC_HOTKEY = &HF150&   '激活与应用程序指定的热键关联的窗口。lParam参数标识要激活的窗口
Public Const SC_HSCROLL = &HF080&  '水平滚动
Public Const SC_KEYMENU = &HF100&  '作为击键的结果检索“窗口”菜单。有关更多信息，请参见备注部分
Public Const SC_MONITORPOWER = &HF170& '设置显示的状态。此命令支持具有节能功能的设备，如电池供电的个人计算机.lParam参数可以具有以下值：-1(显示正在打开)1(显示将进入低功耗)2(显示被关闭)
Public Const SC_MOUSEMENU = &HF090&    '作为鼠标单击的结果检索窗口菜单
Public Const SC_NEXTWINDOW = &HF040&   '移到下一个窗口
Public Const SC_PREVWINDOW = &HF050&   '移到前一个窗口
Public Const SC_SCREENSAVE = &HF140&   '执行System.ini文件的[boot]部分中指定的屏幕保护程序应用程序。
Public Const SC_TASKLIST = &HF130& '激活“开始”菜单
Public Const SC_VSCROLL = &HF070&  '垂直滚动
Public Const SIZE_RESTORED = 0
Public Const SIZE_MINIMIZED = 1
Public Const SIZE_MAXIMIZED = 2
Public Const SIZE_MAXSHOW = 3
Public Const SIZE_MAXHIDE = 4

Public Const WM_MOUSEMOVE = &H200
'#define WM_MOUSEMOVE                    0x0200
'Parameters
'wParam
Public Const MK_CONTROL = &H8 'CTRL 键关闭?
Public Const MK_LBUTTON = &H1 '鼠标左键已按下?
Public Const MK_MBUTTON = &H10 '鼠标中键关闭?
Public Const MK_RBUTTON = &H2 '鼠标右键处于关闭状态?
Public Const MK_SHIFT = &H4 'SHIFT 键关闭?
Public Const MK_XBUTTON1 = &H20 '第一个 X 按钮已关闭。
Public Const MK_XBUTTON2 = &H40 '第二个 X 按钮已关闭。

Public Const WM_LBUTTONDOWN = &H201
Public Const WM_LBUTTONUP = &H202
Public Const WM_LBUTTONDBLCLK = &H203
Public Const WM_RBUTTONDOWN = &H204
Public Const WM_RBUTTONUP = &H205
Public Const WM_RBUTTONDBLCLK = &H206
Public Const WM_MBUTTONDOWN = &H207
Public Const WM_MBUTTONUP = &H208
Public Const WM_MBUTTONDBLCLK = &H209
Public Const WM_XBUTTONDBLCLK = &H20D
Public Const WM_XBUTTONDOWN = &H20B
Public Const WM_XBUTTONUP = &H20C


Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long '取设备信息
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function SetProcessDpiAwareness Lib "Shcore.dll" (ByVal value As Long) As Long
'typedef enum PROCESS_DPI_AWARENESS {
'  PROCESS_DPI_UNAWARE = 0,'DPI 不知道。 此应用不缩放 DPI 更改，
'  PROCESS_SYSTEM_DPI_AWARE = 1,'系统 DPI 感知。
'  PROCESS_PER_MONITOR_DPI_AWARE = 2'每个监视器 DPI 感知。
'} ;
'设置此DPI感知后，此程序调用的任何非逻辑坐标将会为实际系统坐标
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Public Declare Function MoveWindow Lib "user32" (ByVal hwnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long

Private Const GWL_WNDPROC = -4
Public Const GWL_USERDATA = (-21)
Dim lpPrevWndProc(4) As Long
Dim 可以改变大小(4) As Boolean
Dim 点击了最大化等按钮(4) As Boolean

    Public Type 宽高字体布局倍数
        高 As Single
        宽 As Single
        字 As Single
        top As Single
        left As Single
        句柄 As Long
    End Type
    
Private Type 窗口结构
    left As Long
    top As Long
    Right As Long
    Bottom As Long
End Type


Dim 原窗口信息 As 窗口结构
Dim 标签控件  As 窗口结构
Dim 文本框控件  As 窗口结构
Dim 按钮控件  As 窗口结构
Dim 复选框控件  As 窗口结构

'字体大小可以使用此倍数？
Dim 自动缩放系数  As 窗口结构
Public 布局宽度比  As Single, 布局高度比 As Single
Public 原始布局宽度比  As Single, 原始布局高度比 As Single

Public Sub 自动缩放装载原信息(ByVal 控件句柄 As Long)
        
End Sub

Public Function 校验常数(ByVal 被检验的数 As Long, ByVal 要比对的数 As Long) As Boolean
    Dim 缓存值 As Long
    缓存值 = 被检验的数 Or 要比对的数
    校验常数 = (被检验的数 = 缓存值)
End Function

Public Function Hook(ByVal hwnd As Long, ByVal 编号 As Long) As Long
        Dim pOld As Long
        If 编号 = 0 Then 'MIDI回调使用
                pOld = SetWindowLong(hwnd, GWL_WNDPROC, AddressOf WindowProc)
            ElseIf 编号 = 1 Then '主窗口使用
                'pOld = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc1)
            ElseIf 编号 = 2 Then '控制窗口使用
                'pOld = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc2)
            ElseIf 编号 = 3 Then '菜单窗口使用
                'pOld = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc3)
            ElseIf 编号 = 4 Then '帮助窗口使用
                'pOld = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc4)
        End If
        SetWindowLong hwnd, GWL_USERDATA, pOld
        lpPrevWndProc(编号) = pOld
        Hook = pOld
End Function

Public Sub Unhook(ByVal hwnd As Long, ByVal lpWndProc As Long)
  Dim temp As Long
  temp = SetWindowLong(hwnd, GWL_WNDPROC, lpWndProc)
End Sub

Public Function WindowProc(ByVal hw As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long '控制窗口
    Select Case uMsg
        Case WM_DROPFILES
            Dim 文件总数 As Long
                Dim 文件编号 As Long
                Dim 文件字长 As Long
                Dim 文件句柄 As Long
                Dim 文件名缓存 As String * 1025
                文件句柄 = wParam '保存拖放文件的句柄
                文件名缓存 = Space$(1024)
                文件总数 = DragQueryFile(文件句柄, -1, 文件名缓存, 1023)    'DragQueryFile 判定共有多少文件已拖放在窗体中
                ReDim 缓存解析(文件总数 - 1) As String
                For 文件编号 = 0 To 文件总数 - 1
                    文件名缓存 = Space$(1024)
                    文件字长 = DragQueryFile(文件句柄, 文件编号, 文件名缓存, 1023)
                    缓存解析(文件编号) = 删空字符(left$(文件名缓存, 文件字长))
                Next
                Call DragFinish(文件句柄) '释放内部拖放文件事件的句柄
                
                ReDim 执行文件列表(文件总数 - 1) As String
                执行文件列表 = 缓存解析
                当前文件序号 = 0
                Call DragFinish(文件句柄) '释放内部拖放文件事件的句柄
                
                If 批量转换 = True Then
                    专用可播放字符路径 = 执行文件列表(当前文件序号)
                    Form1.Text1(5).Text = 执行文件列表(当前文件序号)
                Else '拖放转换
                    转换参数刷新
                    拖放图像转换
                End If
            
        
        Case WM_SIZE
             Form1.form1当前窗口高 = HIWORD(lParam) * 15
             Form1.form1当前窗体宽 = LOWORD(lParam) * 15
             Form1.form1当前窗口状态 = wParam
            If 点击了最大化等按钮(0) = True Then
                点击了最大化等按钮(0) = False
                If (wParam = SIZE_RESTORED) Or (wParam = SIZE_MAXIMIZED) Then 可以改变大小(0) = True
            End If
        Case WM_EXITSIZEMOVE
            可以改变大小(0) = True
        Case WM_USER + 1
        Case WM_SYSCOMMAND '标题点击,lParam的低位和高位包含了鼠标X,Y信息
            If 校验常数(wParam, SC_MAXIMIZE) Or 校验常数(wParam, SC_RESTORE) Then 点击了最大化等按钮(0) = True '最大化和还原
    End Select
    If 可以改变大小(0) = True Then
        可以改变大小(0) = False
         Form1.form1FormResize
    End If
    WindowProc = CallWindowProc(lpPrevWndProc(0), hw, uMsg, wParam, lParam) '调用原来的窗口过程
End Function
Public Function HIWORD(ByVal LongIn As Long) As Long
  HIWORD = (LongIn And &HFFFF0000) / &H10000 ' 取出32位值的高16位
End Function
Public Function LOWORD(ByVal LongIn As Long) As Long
      LOWORD = LongIn And &HFFFF& ' 取出32位值的低16位
End Function
Public Function HBIT(ByVal HIn As Long) As Long
    HBIT = (HIn And &HFF00&) \ &H100 ' 取出16位值的高8位
End Function
Public Function LBIT(ByVal LIn As Long) As Long
    LBIT = LIn And &HFF& ' 取出16位值的低8位
End Function



