Attribute VB_Name = "Istream模块"
Option Explicit
'载入图像之后别忘记释放Image，否则会造成MemoryLeak内存泄漏(另外如果没有Dispose掉的话这个文件是被占用的)。
   Private Declare Sub CreateStreamOnHGlobal Lib "ole32.dll" (ByVal hGlobal As Long, ByVal fDeleteOnRelease As Long, ByRef ppstm As Any)

'但是，函数第一个参数需要的是一个内存句柄而不是内存地址，这两个值有时一样有时不一样。当调用申请内存GlobalAlloc函数使用GMEM_FIXED参数时候它们相同，其它时候它们不同
'，一个数组的内存空间是否是GMEM_FIXED申请的取决于数组的声明位置等各种因素。所以我们可不能这么冒险假定hMem=pMem。
'那我们如何得到数据的内存句柄呢？新申请一块内存就得到句柄了，然后我们只需要复制数据即可。

    '声明部分如下
      
    Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
      
    Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
      
    Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
      
    Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
      
    Private Declare Sub RtlMoveMemory Lib "kernel32" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
      
    Const GMEM_MOVEABLE As Long = &H2
      
      
      
    '实现部分如下
    Public Function bitmapToStream(bitmap As Long) As Boolean
    
   
    Dim img As Long
      
    Dim ResData() As Byte, IStream As Object
      
      
      
    'ResData = LoadResData(101, "CUSTOM")  '获取数据
      
        
      
    '接下来需要一个内存句柄而不是内存地址
      
    Dim hMemObj As Long, pMem As Long
      
    hMemObj = GlobalAlloc(GMEM_MOVEABLE, bitmap大小) 'UBound(ResData) + 1) '申请新内存获得句柄
      
    pMem = GlobalLock(hMemObj) '锁定内存块，返回内存块的指针
      
    If pMem = 0 Then  '分配内存失败
      
        MsgBox "Global alloc failed!"
      
        Exit Function
      
    End If
      
    RtlMoveMemory ByVal pMem, ResData(0), bitmap大小 'UBound(ResData) + 1 '复制源数据到新内存。
    '注：最后一个参数，传递的是数据的字节数，由于数组是字节类型，所以数组有多少个元素，就有多少个字节
      
    GlobalUnlock hMemObj '解锁
      
    CreateStreamOnHGlobal ByVal hMemObj, False, IStream  '根据新内存句柄创建IStream
      
      
    'GdipSaveImageToStream bitmap,IStream,
      
    'GdipLoadImageFromStream IStream, img  '建立Image
      
    Set IStream = Nothing
      
    GlobalFree hMemObj  '释放新内存
      
    'GdipDisposeImage img   '图片不要忘记释放了
 End Function
