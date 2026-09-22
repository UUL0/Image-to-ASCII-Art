VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form Form1 
   Caption         =   "图片转字符画（部分应用需管理员运行）"
   ClientHeight    =   5340
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9900
   BeginProperty Font 
      Name            =   "宋体"
      Size            =   6.75
      Charset         =   134
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5340
   ScaleWidth      =   9900
   StartUpPosition =   3  '窗口缺省
   Begin VB.CheckBox Check1 
      Caption         =   "一键千星动画"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   5
      Left            =   6780
      TabIndex        =   49
      ToolTipText     =   "仅转富文本动画勾选"
      Top             =   1320
      Width           =   1710
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   10
      Left            =   5880
      TabIndex        =   47
      Text            =   "0"
      ToolTipText     =   "0为默认，全部行后追加"
      Top             =   1320
      Width           =   870
   End
   Begin VB.CheckBox Check1 
      Caption         =   "平均色"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   4
      Left            =   3540
      TabIndex        =   45
      ToolTipText     =   "计算和输出图片的平均色值专用"
      Top             =   840
      Width           =   915
   End
   Begin VB.CheckBox Check1 
      Caption         =   "显示原画"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   3
      Left            =   6705
      TabIndex        =   44
      ToolTipText     =   "播放时显示原图，与帧播放同步，需要注意转换参数必须存在"
      Top             =   3690
      Width           =   1020
   End
   Begin VB.CheckBox Check1 
      Caption         =   "颜色"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   2
      Left            =   4710
      TabIndex        =   43
      ToolTipText     =   "黑白模式下可以自定颜色，仅在游戏中有效"
      Top             =   1140
      Value           =   1  'Checked
      Width           =   690
   End
   Begin VB.CheckBox Check1 
      Caption         =   "播放声音"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   1
      Left            =   5160
      TabIndex        =   42
      Top             =   4635
      Width           =   1050
   End
   Begin VB.Frame Frame1 
      Caption         =   "游戏分辨率"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Index           =   3
      Left            =   3135
      TabIndex        =   39
      ToolTipText     =   "不同分辨率有不同的输出对策"
      Top             =   1245
      Width           =   1335
      Begin VB.OptionButton Option1 
         Caption         =   "1366x768"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   9
         Left            =   75
         TabIndex        =   41
         Top             =   285
         Value           =   -1  'True
         Width           =   1110
      End
      Begin VB.OptionButton Option1 
         Caption         =   "1920*1080"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   8
         Left            =   75
         TabIndex        =   40
         Top             =   540
         Width           =   1140
      End
   End
   Begin VB.OptionButton Option1 
      Caption         =   "拖放转换"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   7
      Left            =   3510
      TabIndex        =   38
      ToolTipText     =   "拖动一个或多个jpg/png文件到此处后立即转换为字符画文本"
      Top             =   570
      Width           =   1050
   End
   Begin VB.OptionButton Option1 
      Caption         =   "批量转换"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   6
      Left            =   3510
      TabIndex        =   37
      Top             =   285
      Value           =   -1  'True
      Width           =   1080
   End
   Begin VB.CommandButton Command1 
      Caption         =   "打开文件"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   4
      Left            =   8460
      TabIndex        =   35
      ToolTipText     =   "拖放播放文件后必须打开！"
      Top             =   3960
      Width           =   885
   End
   Begin VB.CommandButton Command1 
      Caption         =   "设置预览字体"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   3
      Left            =   6270
      TabIndex        =   34
      Top             =   4575
      Width           =   1350
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   2310
      Top             =   1575
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Flags           =   1
   End
   Begin VB.CommandButton Command1 
      Caption         =   "普通字符画预览|关"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   2
      Left            =   7710
      TabIndex        =   33
      Top             =   4575
      Width           =   1815
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   9
      Left            =   8865
      TabIndex        =   31
      Text            =   "10"
      Top             =   3690
      Width           =   690
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   8
      Left            =   8160
      TabIndex        =   30
      Text            =   "0"
      Top             =   960
      Width           =   870
   End
   Begin VB.CheckBox Check1 
      Caption         =   "格式编号"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   0
      Left            =   8205
      TabIndex        =   29
      ToolTipText     =   "根据编号位数在前面补0"
      Top             =   2145
      Value           =   1  'Checked
      Width           =   1050
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   6300
      Top             =   3720
   End
   Begin VB.CommandButton Command1 
      Caption         =   "默认灰度字符"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   1
      Left            =   1470
      TabIndex        =   28
      Top             =   4770
      Width           =   1380
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   7
      Left            =   45
      MaxLength       =   9999
      TabIndex        =   26
      Top             =   5070
      Width           =   9465
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   6
      Left            =   8865
      TabIndex        =   24
      Text            =   "0"
      Top             =   3330
      Width           =   675
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   5
      Left            =   4710
      TabIndex        =   22
      Text            =   "Text2"
      Top             =   4290
      Width           =   4845
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   4
      Left            =   8865
      Locked          =   -1  'True
      TabIndex        =   20
      Text            =   "117"
      ToolTipText     =   "鼠标点一下，在文本框中按下想要设置的按键"
      Top             =   2925
      Width           =   660
   End
   Begin VB.Frame Frame1 
      Caption         =   "控制模式"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   990
      Index           =   2
      Left            =   4710
      TabIndex        =   17
      Top             =   2985
      Width           =   1890
      Begin VB.OptionButton Option1 
         Caption         =   "手动复制粘贴"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   5
         Left            =   105
         TabIndex        =   19
         ToolTipText     =   "指定窗口中按下Ctrl+A全选后自动设置粘贴内容，按下Ctrl+V时由系统进行粘贴"
         Top             =   585
         Width           =   1500
      End
      Begin VB.OptionButton Option1 
         Caption         =   "自动复制粘贴"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   4
         Left            =   105
         TabIndex        =   18
         ToolTipText     =   "在指定窗口中，按下控制热键自动粘贴字符"
         Top             =   255
         Value           =   -1  'True
         Width           =   1425
      End
   End
   Begin VB.PictureBox Picture1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   0
      Left            =   2055
      ScaleHeight     =   101
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   146
      TabIndex        =   16
      ToolTipText     =   "放大预览"
      Top             =   2295
      Width           =   2250
   End
   Begin VB.ComboBox Combo1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   0
      ItemData        =   "Form1.frx":74C2
      Left            =   8535
      List            =   "Form1.frx":74CC
      TabIndex        =   15
      Text            =   ".png"
      Top             =   2445
      Width           =   975
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   3
      Left            =   6075
      TabIndex        =   13
      Text            =   "BV1xx411c79H【東方】Bad Apple!! ＰＶ【影絵】_哔哩哔哩_bilibili"
      Top             =   2445
      Width           =   2445
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   0
      Left            =   6075
      TabIndex        =   11
      Top             =   1755
      Width           =   3420
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   2
      Left            =   7215
      TabIndex        =   8
      Text            =   "0001"
      Top             =   2100
      Width           =   870
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   1
      Left            =   6075
      TabIndex        =   7
      Text            =   "0001"
      Top             =   2100
      Width           =   810
   End
   Begin VB.Frame Frame1 
      Caption         =   "输出类型"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1050
      Index           =   1
      Left            =   6015
      TabIndex        =   2
      Top             =   105
      Width           =   2025
      Begin VB.OptionButton Option1 
         Caption         =   "普通字符画文件"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   3
         Left            =   75
         TabIndex        =   6
         ToolTipText     =   "一张图片对应一个txt文件"
         Top             =   660
         Width           =   1620
      End
      Begin VB.OptionButton Option1 
         Caption         =   "专用可播放文件"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   5
         ToolTipText     =   "在原神特定窗口中实现字符画连续播放，视频宽度调整：1366：44*；1080：46*"
         Top             =   285
         Value           =   -1  'True
         Width           =   1635
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "图像颜色"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Index           =   0
      Left            =   4620
      TabIndex        =   1
      Top             =   0
      Width           =   1335
      Begin VB.OptionButton Option1 
         Caption         =   "灰度2"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   10
         Left            =   120
         TabIndex        =   46
         ToolTipText     =   "用于平均色计算，不同计算方式"
         Top             =   540
         Width           =   855
      End
      Begin VB.OptionButton Option1 
         Caption         =   "彩色"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   4
         ToolTipText     =   "仅在游戏中可用，可能卡顿，高分辨率不建议"
         Top             =   780
         Width           =   720
      End
      Begin VB.OptionButton Option1 
         Caption         =   "灰度"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   705
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "图转字符"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Index           =   0
      Left            =   8145
      TabIndex        =   0
      ToolTipText     =   "一键转换"
      Top             =   150
      Width           =   1200
   End
   Begin VB.Label Label1 
      Caption         =   "标签追加,行="
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   10
      Left            =   4740
      TabIndex        =   48
      ToolTipText     =   "每N行追加</color>"
      Top             =   1380
      Width           =   1170
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H000000FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "停止"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   9
      Left            =   6690
      TabIndex        =   36
      ToolTipText     =   "播放状态指示"
      Top             =   3255
      Width           =   675
   End
   Begin VB.Label Label1 
      Caption         =   "播放帧率:"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   8
      Left            =   8010
      TabIndex        =   32
      ToolTipText     =   "帧率不建议太高，复制粘贴需要等待"
      Top             =   3720
      Width           =   870
   End
   Begin VB.Label Label1 
      Caption         =   "灰度字符0~255："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   7
      Left            =   60
      TabIndex        =   27
      Top             =   4800
      Width           =   1425
   End
   Begin VB.Label Label1 
      Caption         =   "设置帧播放位置:"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   6
      Left            =   7470
      TabIndex        =   25
      ToolTipText     =   "从指定帧位置播放"
      Top             =   3360
      Width           =   1425
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "专用播放字符画文件路径（可拖动到窗口）："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   5
      Left            =   4725
      TabIndex        =   23
      Top             =   4035
      Width           =   3600
   End
   Begin VB.Label Label1 
      Caption         =   "设置播放/停止键(默认F6):"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   4
      Left            =   6660
      TabIndex        =   21
      ToolTipText     =   "播放和停止控制按键"
      Top             =   2955
      Width           =   2160
   End
   Begin VB.Label Label1 
      Caption         =   "图像前缀名："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   3
      Left            =   5085
      TabIndex        =   14
      ToolTipText     =   "不包含后缀数字编号"
      Top             =   2490
      Width           =   990
   End
   Begin VB.Label Label1 
      Caption         =   "~"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   165
      Index           =   2
      Left            =   7005
      TabIndex        =   12
      Top             =   2205
      Width           =   120
   End
   Begin VB.Label Label1 
      Caption         =   "图像编号范围："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   1
      Left            =   4890
      TabIndex        =   10
      ToolTipText     =   "文件名后面的数字编号，需要注意格式"
      Top             =   2145
      Width           =   1170
   End
   Begin VB.Label Label1 
      Caption         =   "图像文件夹路径："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Index           =   0
      Left            =   4710
      TabIndex        =   9
      Top             =   1815
      Width           =   1365
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'代码整合、编程构思由米游社@米画哟完成

'图像颜色值获取相关代码来自：http://vistaswx.com/blog/article/category/tutorial/page/2

'程序编写：米游社@米画哟
'程序作者：@米画哟
'模块编写：@米画哟
'窗体布局：@米画哟

'程序主逻辑、结构由@米画哟完成

'作者非专业人士，请不要攻击作者

Public form1当前窗体宽 As Long, form1当前窗口高 As Long, form1当前窗口状态 As Integer    '因为formResize是在窗体改变大小前触发
Dim 全局缩放倍数 As Single, 默认窗口高 As Long, 默认窗口宽 As Long
Dim 缩放时 As Long
Dim Label缩放(64) As 宽高字体布局倍数
Dim Text缩放(64) As 宽高字体布局倍数
Dim Command缩放(64) As 宽高字体布局倍数
Dim Frame缩放(64) As 宽高字体布局倍数
Dim Option缩放(64) As 宽高字体布局倍数
Dim Combo缩放(64) As 宽高字体布局倍数
Dim check缩放(64) As 宽高字体布局倍数
Dim picture缩放(64) As 宽高字体布局倍数
' 使用GDI+函数库对图片像素值颜色获取代码来自：
'http://vistaswx.com/blog/article/category/tutorial/page/2
'VB6 GDI+ 入门教程[9] Bitmap魔法(2):数据读写
'2009 年 9 月 16 日 11条评论
'标签: Bitmap,GdiPlus,vb 分类: Tutorial,VB6 GDI+
'点击下载 vIstaswx VB6 Gdi+ 模块(最后更新 2011/2/8)
'
'导读:
'本节介绍了一下Gdi 中进行数据直接读写的方法
'
'1.GdipBitmapGetPixel
'2.GdipBitmapSetPixel
'3.GdipBitmapLockBits & GdipBitmapUnlockBits
'1.GdipBitmapGetPixel
'我们似乎一直在纳闷，GDI+中怎么拿到图片的数据呢？（我们之前一直都是绘制）。这一节，你就会拿数据了。
'拿数据，无非就是取得一个点的ARGB值，而且往往我们要获取所有的点的值。
'纵观GDI+的模块中的API，我们寻觅到了这个API：GdipBitmapGetPixel。如名，它是用于得到像素（点）的，事实上的确是。这个函数传出的变量包含了指定点的颜色值（AARRGGBB[16]）。
'此函数用起来及其方便，像VB中的Point(X,Y)函数一样。
'
'例如:
'
'Dim color As Long
'GdipBitmapGetPixel bitmap, 0, 0, color
'Debug.Print Hex(color)
'
'这样我们就拿到了bitmap中点(0,0)的颜色。
'
'再说回来，怎么拿到所有颜色呢？无非如此罢了：
'
'Dim color() As Long
'Dim i As Long, j As Long
'
'ReDim color(BitmapWidth - 1, BitmapHeight - 1)
'For i = 0 To BitmapWidth - 1
'    For j = 0 To BitmapHeight - 1
'        GdipBitmapGetPixel bitmap, i, j, color(i, j)
'    Next
'Next
'注意:
'其中，bitmap就是拿颜色的位图；
'BitmapWidth , BitmapHeight分别是用GdipGetImageWidth, GdipGetImageHeight得到的Bitmap的尺寸?
'
'2.GdipBitmapSetPixel
'类比着，我们设置Bitmap中的某一个点也是很容易的，API是GdipBitmapSetPixel。代码类似于GdipBitmapGetPixel。
'例如:
'
'GdipBitmapSetPixel bitmap, 0, 0, &HFF000000
'这句把bitmap位图中点(0,0)设置为黑色。
'
'
'3.GdipBitmapLockBits & GdipBitmapUnlockBits
'看看名字，LockBits，锁定……锁定是什么呢……这个先不要管他。不知你有没有发现前面2个得到颜色/设置颜色的GDI+函数巨慢无比？（不过貌似比VB中的Point快）。为什么呢？其实我也不知道（怎么可能呢？）
'在我这台破烂电脑上，一幅800*800左右的图片，Get所有的Pixel花费了约1s……，那么1024*768怎么办？更大的怎么办？有没有更快的？
'答案是，有。用什么？就是这个——GdipBitmapLockBits。
'GdipBitmapLockBits，GdipBitmapUnlockBits是一对函数，他们可以将Bitmap上数据映射到内存和将内存中位图数据写回Bitmap，这个函数是一整块的，非常适合处理一大片的点——例如整个图像。
'演示代码:

Dim bitmap As Long, rc As RECTL
Dim data() As Long
 
Dim graphics As Long


Private Sub Check1_Click(Index As Integer)
    If Index = 1 Then
        MsgBox "太卡了~快去后期处理吧"
    End If
    If Index = 2 Then
        
        是否添加颜色 = False
        If Check1(2).value = 1 Then
            CommonDialog1.Flags = 0 ' &H3 Or &H100   'cdlCFEffects或 &H100等效,这里只能用or
            CommonDialog1.ShowColor
            添加黑白颜色值 = StrReverse(Right(Hex(CommonDialog1.color), 6))
            是否添加颜色 = True
        End If
    End If
    If Index = 3 Then
        预览原画 = False
        Form2.Visible = False
        If Check1(3).value = 1 Then
            MsgBox "注意播放的文件必须是刚刚转换的，注意转换的参数一定要和字符转换前的一样"
            Load Form2
            Form2.Visible = True
            
            预览原画 = True
        End If
    End If
    
    If Index = 4 Then
        If Check1(4).value = 1 Then
                平均色计算开关 = True
            Else
                平均色计算开关 = False
        End If
    End If
    If Index = 5 Then
        If Check1(5).value = 1 Then
            Option1(7).value = True
            Option1(1).value = True
            Check1(2).value = 1
            Text1(10).Text = "4"
            Text1(7).Text = "█"
        End If
    End If
End Sub

Private Sub Command1_Click(Index As Integer)
    On Error Resume Next
    Select Case Index
        Case 0 '转换按钮
            转换参数刷新
            Dim x As Long, y As Long ', s As String
            Dim 平均灰度 As Long, 彩色16进制符 As String, 缓存颜色进制符 As String  '<color=#66ccff>1</color>
            Dim 行字符合并 As String
        
            Dim BmpData As BitmapData
            文件帧累计 = 1
循环:
         Open App.Path & "\" & App.EXEName & "图转字_" & 图像前缀名 & Replace(Date, "/", "-", 1, -1, vbBinaryCompare) & "[" & Replace(Time, ":", "：", 1, -1, vbBinaryCompare) & "]" & 图片编号选择 & ".txt" For Output As #1
专用循环:
            Form1.Text1(8).Text = 图片编号选择
            If 格式编号 = True Then
                GdipCreateBitmapFromFile StrPtr(图像文件夹 & 图像前缀名 & 格式化32位二进制(图片编号选择, 格式位数, 格式位数, "") & 图像格式), bitmap
                
            Else
                GdipCreateBitmapFromFile StrPtr(图像文件夹 & 图像前缀名 & 图片编号选择 & 图像格式), bitmap
            End If
            GdipGetImageWidth bitmap, rc.Right
            GdipGetImageHeight bitmap, rc.Bottom
            高分辨率 = False
            bitmap大小 = rc.Right * rc.Bottom
             If rc.Right * rc.Bottom > 20000 Then 高分辨率 = True
             
            盒子像素大小 = Picture1(0).ScaleHeight / rc.Bottom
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
        '    循环还原ARGB data(30, 21) '对当前颜色解析
        '    Debug.Print Hex(data(30, 21)) '16进制字符预览，AARRGGB
        '    Debug.Print StrReverse(Right(Hex(data(30, 21)), 6))   '取右边6位RGB 16进制字符,透明度暂时不需要，VB中变量需要把字符倒序一下
        '    Debug.Print 还原ARGB缓存.AlphaByte
        '    Debug.Print 还原ARGB缓存.RedByte
        '    Debug.Print 还原ARGB缓存.GreenByte
        '    Debug.Print 还原ARGB缓存.BlueByte
            
           
            If 灰度模式 = True Then
                行字符合并 = ""
                行字符合并 = 分辨率对应开头
                If (是否添加颜色 = True) And (专用播放文件输出 = True) Then
                    行字符合并 = "<color=#" & 添加黑白颜色值 & ">" & 行字符合并
                End If
                   For y = 0 To rc.Bottom - 1
                       For x = 0 To rc.Right - 1
                           If Not 高分辨率 Then Picture1(0).Line (x * 盒子像素大小, y * 盒子像素大小)-((x * 盒子像素大小) + 盒子像素大小, (y * 盒子像素大小) + 盒子像素大小), Val("&H" & StrReverse(Right(Hex(data(x, y)), 6))), BF
                           '灰度模式和彩色模式
                           '灰度模式时使用rgb的平均值
                           '彩色模式时使用标签控制每个字符的颜色
                           '灰度模式：
                           '循环还原ARGB data(x, y)  '对当前颜色解析
                           合并argblong.longval = data(x, y)
                            LSet 还原ARGB缓存 = 合并argblong
                            
                           平均灰度 = 还原ARGB缓存.RedByte 'byte计算时会溢出
                           平均灰度 = 平均灰度 + 还原ARGB缓存.GreenByte
                           平均灰度 = 平均灰度 + 还原ARGB缓存.BlueByte
                           
                           平均灰度 = 平均灰度 / 3 '整除，得出平均值
                           '彩色16进制符 = StrReverse(Right(Hex(data(x, y)), 6))
                           '灰度模式字符替换，0~255个字符或合并的字符串，用于不同像素宽度统一化
                           '彩色时需要考虑到字符画内容的边缘角度
                           
                           'data(j, i) = data(j, i) + data(j, i) '颜色变换
                           行字符合并 = 行字符合并 & Mid(灰度字符存, Fix(平均灰度 / 灰度系数) + 1, 1) '灰度转换字符(平均灰度)
                            
                           
                       Next
                       'If 专用播放文件输出 = False Then 行字符合并 = 行字符合并 & Chr(10)
                       If 专用播放文件输出 = False Then
                            Print #1, 行字符合并   '打印一行到文件
                            行字符合并 = ""
                       End If
                       
                   Next
                   
                   If 专用播放文件输出 = False Then
                        Print #1, "第" & 文件帧累计 & "帧||"
                        文件帧累计 = 文件帧累计 + 1
                    End If
                    If 专用播放文件输出 = True Then
                        If 是否添加颜色 = True Then
                            行字符合并 = 行字符合并 & 分辨率对应结尾 & "</color>"
                        End If
                        Print #1, 行字符合并 & 分辨率对应结尾 '打印一行到文件
                    End If
            
            Else '彩色模式
                彩色16进制符 = ""
                缓存颜色进制符 = ""
                行字符合并 = 分辨率对应开头
                For y = 0 To rc.Bottom - 1
                    For x = 0 To rc.Right - 1
                        Picture1(0).Line (x * 盒子像素大小, y * 盒子像素大小)-((x * 盒子像素大小) + 盒子像素大小, (y * 盒子像素大小) + 盒子像素大小), Val("&H" & StrReverse(Right(Hex(data(x, y)), 6))), BF
                        彩色16进制符 = StrReverse(Right(Hex(data(x, y)), 6))
                        If 行字符合并 = 分辨率对应开头 Then '第一次标签添加
                            行字符合并 = 行字符合并 & "<color=#" & 彩色16进制符 & ">" & 彩色字符块
                        Else
                            '行字符合并 = 行字符合并 & "<color=#" & 彩色16进制符 & ">o" & "</color>"    '灰度转换字符(平均灰度)
                            If 缓存颜色进制符 <> 彩色16进制符 Then '颜色和上次不一样，则追加结束标志符，然后添加新颜色
                                行字符合并 = 行字符合并 & "</color>" & "<color=#" & 彩色16进制符 & ">" & 彩色字符块
                            Else '和上次颜色一样
                                行字符合并 = 行字符合并 & 彩色字符块
                            End If
                        End If
                        缓存颜色进制符 = 彩色16进制符 '用于相同像素减少标签数量
                    Next
                Next
                行字符合并 = 行字符合并 & "</color>"
                Print #1, 行字符合并 & 分辨率对应结尾 '打印一行到文件
            
            End If
            
            GdipBitmapUnlockBits bitmap, BmpData
         
            GdipCreateFromHDC Me.hdc, graphics
            GdipDrawImageRectI graphics, bitmap, 0, 0, rc.Right, rc.Bottom
            GdipDeleteGraphics graphics
         
            GdipDisposeImage bitmap
            DoEvents
            
            'If 专用播放文件输出 = True Then
                图片编号选择 = 图片编号选择 + 1
                If 图片编号选择 <= 图像编号结束 Then
                    GoTo 专用循环:
                End If
            'End If
            
            Close #1 '关闭输出
            
            
'            If 专用播放文件输出 = False Then
'                图片编号选择 = 图片编号选择 + 1
'                If 图片编号选择 <= 图像编号结束 Then
'                    GoTo 循环:
'                End If
'            End If
            
        Case 1 '恢复到默认字符
            Form1.Text1(7).Text = 默认灰度字符
        Case 2 '普通字符画预览
            '帧分割格式:第1帧||
                Debug.Print 专用播放文件输出
            If Command1(2).Caption = "普通字符画预览|关" Then
                播放参数刷新
                Err.Clear
                If UBound(专用字符播放) = 0 Then
                    
                End If
                If Err.Number <> 0 Then
                    MsgBox "先打开文件"
                End If
                Load Form2
                Form2.Visible = True
                QueryPerformanceCounter 微秒存储 '设置初始时间

                Timer1.Interval = 1 '设置定时器频率
                专用播放模式 = 2
                Command1(2).Caption = "普通字符画预览|开"
            Else
                专用播放模式 = 0 '关闭播放
                Timer1.Interval = 100 '设置定时器频率
                Form2.Visible = False
                Command1(2).Caption = "普通字符画预览|关"
            End If
        Case 3 '设置窗口2的字体
            If Command1(2).Caption = "普通字符画预览|关" Then
                Load Form2
                Form2.Visible = True
            End If
            CommonDialog1.Flags = &H3 Or &H100   'cdlCFEffects或 &H100等效,这里只能用or
            CommonDialog1.ShowFont
            With CommonDialog1
                .Flags = &H100
                Form2.Font = .FontName
                Form2.FontSize = .FontSize
                Form2.FontBold = .FontBold
                Form2.FontItalic = .FontItalic
                Form2.FontStrikethru = .FontStrikethru
                Form2.ForeColor = .color
            End With
        Case 4 '打开文件
            转换参数刷新
            播放参数刷新
            ReDim 储存数组(FileLen(专用可播放字符路径) - 1) As Byte '文件数据容器
                Open 专用可播放字符路径 For Binary As #2 '读取文件数据
                    Get #2, , 储存数组
                Close #2
                If 专用播放文件输出 = False Then
                    专用字符播放 = Split(StrConv(储存数组, vbUnicode), "||") '分行存入数组
                Else
                    专用字符播放 = Split(StrConv(储存数组, vbUnicode), vbCrLf) '分行存入数组
                End If
                文件帧累计 = UBound(专用字符播放)
                If 帧播放位置 > 文件帧累计 Then
                    帧播放位置 = 0
                End If
                Debug.Print UBound(储存数组)
    End Select
End Sub

Private Sub Form_Load()
    InitGDIPlus
    QueryPerformanceFrequency 计时器频率
    QueryPerformanceCounter 微秒存储
    
    If (IsUserAnAdmin <> 0) And (LBIT(LOWORD(GetVersion)) > 5) Then
        ChangeWindowMessageFilter 563, 1 '放行文件拖动消息
        ChangeWindowMessageFilter 73, 1 '放行文件拖动消息
    End If
    Call DragAcceptFiles(Me.hwnd, True)
    
    原始布局宽度比 = GetDeviceCaps(GetDC(0), 118) / GetDeviceCaps(GetDC(0), 8)
    原始布局高度比 = GetDeviceCaps(GetDC(0), 117) / GetDeviceCaps(GetDC(0), 10)
    SetProcessDpiAwareness 1 '1,'系统 DPI 感知。
    布局倍数初始
    模块初始
    form1FormResize
    Me.Show
    彩色字符块 = "a"
    If (IsUserAnAdmin <> 0) Then Me.Caption = Me.Caption & "::管理员"
    Me.Tag = Hook(Me.hwnd, 0)
    'Picture1(1).Line (0, 0)-(255, 200), RGB(255, 0, 0), BF
    Picture1(0).Line (0, 0)-(255, 200), RGB(255, 0, 0), BF
End Sub
 

Private Sub Option1_Click(Index As Integer)
    If (Index = 6) Or (Index = 7) Then
        批量转换 = Form1.Option1(6).value
    End If
    
    If (Index = 8) Or (Index = 9) Then
         If Form1.Option1(9).value = True Then
            分辨率对应开头 = " "
            分辨率对应结尾 = " "
         Else
            分辨率对应开头 = " "
            分辨率对应结尾 = " "
         End If
    End If
End Sub

Private Sub Text1_Change(Index As Integer)
    Select Case Index
        Case 7
            彩色字符块 = Text1(7).Text
        Case 10
            追加标签分行数 = Val(Text1(10).Text)
    End Select
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    Select Case Index
        Case 4 '播放热键控制
            Command1(0).SetFocus
            Text1(4).Text = KeyCode
            播放控制键 = KeyCode
    End Select
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Unload Form2
    Unhook Me.hwnd, Me.Tag
    TerminateGDIPlus
End Sub

Private Sub 布局倍数初始()
    form1当前窗口状态 = Me.WindowState
    form1当前窗体宽 = Me.ScaleWidth
    form1当前窗口高 = Me.ScaleHeight
    默认窗口高 = form1当前窗口高
    默认窗口宽 = form1当前窗体宽
    全局缩放倍数 = 1 '原始布局宽度比  '1
    For 缩放时 = 0 To Label1.UBound
        With Label1(缩放时)
            Label缩放(缩放时).高 = .Height / 默认窗口高
            Label缩放(缩放时).宽 = .Width / 默认窗口宽
            Label缩放(缩放时).字 = .Font.Size / 默认窗口高
            Label缩放(缩放时).top = .top / 默认窗口高
            Label缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Text1.UBound
        With Text1(缩放时)
            Text缩放(缩放时).高 = .Height / 默认窗口高
            Text缩放(缩放时).宽 = .Width / 默认窗口宽
            Text缩放(缩放时).字 = .Font.Size / 默认窗口高
            Text缩放(缩放时).top = .top / 默认窗口高
            Text缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Command1.UBound
        With Command1(缩放时)
            Command缩放(缩放时).高 = .Height / 默认窗口高
            Command缩放(缩放时).宽 = .Width / 默认窗口宽
            Command缩放(缩放时).字 = .Font.Size / 默认窗口高
            Command缩放(缩放时).top = .top / 默认窗口高
            Command缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Frame1.UBound
        With Frame1(缩放时)
            Frame缩放(缩放时).高 = .Height / 默认窗口高
            Frame缩放(缩放时).宽 = .Width / 默认窗口宽
            Frame缩放(缩放时).字 = .Font.Size / 默认窗口高
            Frame缩放(缩放时).top = .top / 默认窗口高
            Frame缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Option1.UBound
        With Option1(缩放时)
            Option缩放(缩放时).高 = .Height / 默认窗口高
            Option缩放(缩放时).宽 = .Width / 默认窗口宽
            Option缩放(缩放时).字 = .Font.Size / 默认窗口高
            Option缩放(缩放时).top = .top / 默认窗口高
            Option缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Combo1.UBound
        With Combo1(缩放时)
            Combo缩放(缩放时).高 = .Height / 默认窗口高
            Combo缩放(缩放时).宽 = .Width / 默认窗口宽
            Combo缩放(缩放时).字 = .Font.Size / 默认窗口高
            Combo缩放(缩放时).top = .top / 默认窗口高
            Combo缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Check1.UBound
        With Check1(缩放时)
            check缩放(缩放时).高 = .Height / 默认窗口高
            check缩放(缩放时).宽 = .Width / 默认窗口宽
            check缩放(缩放时).字 = .Font.Size / 默认窗口高
            check缩放(缩放时).top = .top / 默认窗口高
            check缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
    For 缩放时 = 0 To Picture1.UBound
        With Picture1(缩放时)
            picture缩放(缩放时).高 = .Height / 默认窗口高
            picture缩放(缩放时).宽 = .Width / 默认窗口宽
            picture缩放(缩放时).top = .top / 默认窗口高
            picture缩放(缩放时).left = .left / 默认窗口宽
        End With
    Next
End Sub
Public Sub form1FormResize()
    On Error Resume Next
    If Form1.form1当前窗口状态 = 1 Then Exit Sub
        For 缩放时 = 0 To Label1.UBound
            With Label1(缩放时)
                .Font.Size = Label缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Label缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Label缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Label缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, Label缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Text1.UBound
            With Text1(缩放时)
                .Font.Size = Text缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Text缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Text缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Text缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, Text缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Command1.UBound
            With Command1(缩放时)
                .Font.Size = Command缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Command缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Command缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Command缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, Command缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Frame1.UBound
            With Frame1(缩放时)
                .Font.Size = Frame缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Frame缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Frame缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Frame缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, Frame缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Option1.UBound
            With Option1(缩放时)
                .Font.Size = Option缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Option缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Option缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Option缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, Option缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Combo1.UBound
            With Combo1(缩放时)
                .Font.Size = Combo缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move Combo缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, Combo缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, Combo缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Check1.UBound
            With Check1(缩放时)
                .Font.Size = check缩放(缩放时).字 * form1当前窗口高 * 全局缩放倍数
                .Move check缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, check缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, check缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, check缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
        For 缩放时 = 0 To Picture1.UBound
            With Picture1(缩放时)
                .Move picture缩放(缩放时).left * form1当前窗体宽 * 全局缩放倍数, picture缩放(缩放时).top * form1当前窗口高 * 全局缩放倍数, picture缩放(缩放时).宽 * form1当前窗体宽 * 全局缩放倍数, picture缩放(缩放时).高 * form1当前窗口高 * 全局缩放倍数
            End With
        Next
End Sub


'取像素值代码来源
'https://www.cnblogs.com/liuzhaoyzz/p/4035044.html
'我们先注意BmpData结构体，它实际上就是数据的设置。
'
'scan0内存地址我们写的是VarPtr(data(0,0))。
'
'stride = 4 * CLng(rc.Right)：扫描宽度，这一个实际上就是二维数组每隔多少字节增加第一维，其中4是Long的存储长度，4个字节。
'
'我们可以把数组的存储想象为一个矩形，gdi+放数据就是从左到右放，放到了边界则从下一行的第一个再从左向右放……
'
'GdipBitmapLockBits:
'
'我们首先用它来得到位图数据，方式是ImageLockModeWrite Or ImageLockModeRead（ImageLockModeUserInputBuf必须写）。即我们传给他的data()，它将把位图数据写入；而在GdipBitmapUnlockBits时候将data()数据写入位图。注意：如果只是Write模式，那么你将得不到原始数据。
'
'data(j, i) = data(j, i) + data(j, i) 这句是一句简单的颜色处理变换，让我们能看到处理效果
'
'GdipBitmapUnlockBits: 完成最后的写入& 释放工作?后面几句是绘制这个新图片用?

'
'    注意:这里LockBits得到的数据data()是data(y,x)，即顺序是(列,行)。Lockbits时候也要按照传入长度和宽度，不然VB会抛给你“Visual Basic 遇到问题需要关闭……
Private Sub Timer1_Timer()
On Error Resume Next

If 专用播放模式 = 2 Then
    GoTo 普通播放:
ElseIf 专用播放模式 = 1 Then
    GoTo 专用播放:
Else
'GetAsyncKeyState(162) = 0 'Ctrl释放

    If ((GetAsyncKeyState(播放控制键) And &H8000) = &H8000) And 检测播放键 = 0 Then
        检测播放键 = 1
        '按下执行的代码
            播放参数刷新
            If 预览原画 Then Form2.Visible = True
            Err.Clear
            If UBound(专用字符播放) = 0 Then

            End If
            If Err.Number <> 0 Then
                MsgBox "先打开文件"
                Exit Sub
            End If
            QueryPerformanceCounter 微秒存储
            Label1(9).Caption = "开始"
            Label1(9).BackColor = RGB(0, 255, 0)
            
            专用播放模式 = 1
         ElseIf GetAsyncKeyState(播放控制键) = 0 And 检测播放键 = 1 Then 检测播放键 = 0
    End If
    Exit Sub
End If
专用播放:

    Text1(6).Text = 帧播放位置
     If ((GetAsyncKeyState(播放控制键) And &H8000) = &H8000) And 检测播放键 = 0 Then
        检测播放键 = 1
        '按下执行的代码
            If 专用播放模式 <> 0 Then
                专用播放模式 = 0 '关闭播放
                Timer1.Interval = 100
                帧播放位置 = 0
                Label1(9).Caption = "停止"
                Label1(9).BackColor = RGB(255, 0, 0)
            End If
         ElseIf GetAsyncKeyState(播放控制键) = 0 And 检测播放键 = 1 Then 检测播放键 = 0
    End If
        
     If 自动模式 = True Then
             QueryPerformanceCounter 微秒实时
             
            If ((微秒实时 - 微秒存储) / 计时器频率 * 1000) < 帧延时 Then  '距离上一帧小于帧延时时间
                Exit Sub
            End If

            If 帧播放位置 <= 文件帧累计 Then
                keybd_event 162, 29, 0, 驱动序号 '按下Ctrl
                sleepx 10
                keybd_event 65, 30, 0, 驱动序号 '按下A
                keybd_event 65, 30, 2, 驱动序号 '释放A

                Clipboard.Clear '使用前必须先清除
                Clipboard.SetText 专用字符播放(帧播放位置)
                
                sleepx 帧延时
                keybd_event 86, 47, 0, 驱动序号 '按下V
                keybd_event 86, 47, 2, 驱动序号 '释放V
                
                If 预览原画 Then
                    If 格式编号 = True Then
                        绘制图像 图像文件夹 & 图像前缀名 & 格式化32位二进制(帧播放位置, 格式位数, 格式位数, "") & 图像格式
                    Else
                        绘制图像 图像文件夹 & 图像前缀名 & 帧播放位置 & 图像格式
                    End If
                End If
                sleepx 10
                keybd_event 162, 29, 2, 驱动序号 '释放Ctrl
                Else
                    专用播放模式 = 0 '关闭播放
                    Timer1.Interval = 100
                    帧播放位置 = 0
                    Label1(9).Caption = "停止"
                    Label1(9).BackColor = RGB(255, 0, 0)
            End If
            帧播放位置 = 帧播放位置 + 1
            QueryPerformanceCounter 微秒存储
     Else '------------------手动模式
        If ((GetAsyncKeyState(162) And &H8000) = &H8000) And ((GetAsyncKeyState(65) And &H8000) = &H8000) And 检测CtrlA = 0 Then
            检测CtrlA = 1
            '按下执行的代码
            '按下Ctrl+A后，复制下一帧到剪贴板
                If 帧播放位置 <= 文件帧累计 Then
                    Clipboard.Clear '使用前必须先清除
                    Clipboard.SetText 专用字符播放(帧播放位置)
                    If 预览原画 Then
                        If 格式编号 = True Then
                            绘制图像 图像文件夹 & 图像前缀名 & 格式化32位二进制(帧播放位置, 格式位数, 格式位数, "") & 图像格式
                        Else
                            绘制图像 图像文件夹 & 图像前缀名 & 帧播放位置 & 图像格式
                        End If
                    End If
                    Else
                        专用播放模式 = 0 '关闭播放
                        Timer1.Interval = 100
                        帧播放位置 = 0
                        Label1(9).Caption = "停止"
                        Label1(9).BackColor = RGB(255, 0, 0)
                End If
                帧播放位置 = 帧播放位置 + 1
                
             ElseIf GetAsyncKeyState(65) = 0 And 检测CtrlA = 1 Then 检测CtrlA = 0
        End If
    End If
    Exit Sub
普通播放:
    Text1(6).Text = 帧播放位置
    
    
    QueryPerformanceCounter 微秒实时
    If ((微秒实时 - 微秒存储) / 计时器频率 * 1000) < 帧延时 Then  '距离上一帧小于帧延时时间
        Exit Sub
    End If
    
    If 帧播放位置 <= 文件帧累计 Then
        Form2.Cls
        Form2.Print 专用字符播放(帧播放位置)
    Else
        Command1(2).Caption = "普通字符画预览|关"
        专用播放模式 = 0 '关闭播放
        Timer1.Interval = 100
        帧播放位置 = 0
        Form2.Visible = False
        Exit Sub
    End If
    
    帧播放位置 = 帧播放位置 + 1
    
    QueryPerformanceCounter 微秒存储
End Sub
