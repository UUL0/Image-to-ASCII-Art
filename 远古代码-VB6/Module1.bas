Attribute VB_Name = "拖拽函数"
Option Explicit
'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'作者非专业人士，请不要攻击作者

#If Win16 Then
        Public Declare Function IsUserAnAdmin Lib "shell32" Alias "#680" () As Long '非0表示管理员权限
    #Else
        Public Declare Function IsUserAnAdmin Lib "shell32" () As Long '非0表示管理员权限
#End If
Public Declare Function GetVersion Lib "kernel32" () As Long

Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'将消息传答窗口函数
Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
'在窗口结构中为指定的窗口设置信息
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
'message        整数型                  要从过滤器添加或删除的消息。
'dwFlag 整数型                  要执行的操作。为下列值之一：MSGFLT_ADD 添加消息到过滤器，这相当于允许接收该消息。MSGFLT_REMOVE 从过滤器中移除消息。这相当于阻止该消息。
'ChangeWindowMessageFilter(WM_DROPFILES, MSGFLT_ADD);
'    ChangeWindowMessageFilter(0x0049, MSGFLT_ADD);       // 0x0049 == WM_COPYGLOBALDATA
'    //  ChangeWindowMessageFilterEx(m_hWnd, WM_DROPFILES, MSGFLT_ALLOW, NULL);
'    //  ChangeWindowMessageFilterEx(m_hWnd, 0x0049, MSGFLT_ALLOW, NULL);       // 0x0049 == WM_COPYGLOBALDATA
Public Declare Function ChangeWindowMessageFilter Lib "user32.dll" (ByVal message As Long, ByVal dwFlag As Long) As Long '从用户界面特权隔离 (UIPI) 消息过滤器，添加或删除一条消息。如果成功返回true，否则返回false。要获取扩展的错误的信息，请调用GetLastError。该函数XP不可以。
Public Declare Sub DragAcceptFiles Lib "shell32.dll" (ByVal hwnd As Long, ByVal fAccept As Long)
'登记窗口是否接受托动文件的内容
Public Declare Sub DragFinish Lib "shell32.dll" (ByVal hDrop As Long) '释放分配用于托动文件的内容
Public Declare Function DragQueryFile Lib "shell32.dll" Alias "DragQueryFileA" (ByVal hDrop As Long, ByVal UINT As Long, ByVal lpStr As String, ByVal ch As Long) As Long 'UINT为0-文件总数时返回文件路径字符串长度，-1时返回文件总数
'返回托动的文件名
Public Const WM_DROPFILES = &H233
Public Const GWL_WNDPROC = (-4)

Public 当前文件序号 As Long, 执行文件列表() As String

Public Function 删空字符(ByRef 字符串 As String) As String
    Dim i As String, m字符串 As String
    m字符串 = 字符串
删:
    i = Right(m字符串, 1)
    If i = Chr(0) Or i = " " Then m字符串 = left(m字符串, (Len(m字符串) - 1)): GoTo 删 ' " " 不是空格？
    删空字符 = m字符串
End Function
