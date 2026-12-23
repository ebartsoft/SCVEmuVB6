Attribute VB_Name = "modScvWin32"
Option Explicit

Public Const INVALID_HANDLE_VALUE      As Long = -1
Public Const GENERIC_READ              As Long = &H80000000
Public Const GENERIC_WRITE             As Long = &H40000000
Public Const FILE_SHARE_READ           As Long = 1
Public Const FILE_SHARE_WRITE          As Long = 2
Public Const OPEN_EXISTING             As Long = 3
Public Const CREATE_ALWAYS             As Long = 2
Public Const FILE_ATTRIBUTE_NORMAL     As Long = &H80
Public Const FILE_ATTRIBUTE_DIRECTORY  As Long = &H10
Public Const FILE_BEGIN                As Long = 0
Public Const MOVEFILE_REPLACE_EXISTING As Long = 1
Public Const ERROR_ALREADY_EXISTS      As Long = 183

Public Type LARGE_INTEGER
    LowPart  As Long
    HighPart As Long
End Type

Public Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Public Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Public Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As Long, ByRef lpFileSize As LARGE_INTEGER) As Long
Public Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liLow As Long, ByVal liHigh As Long, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Public Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
Public Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long
Public Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Public Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Public Declare Function GetLastError Lib "kernel32" () As Long
Public Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Public Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long

'================================================
' PathDirExists
'================================================
Public Function PathDirExists(ByVal path As String) As Boolean
    On Error GoTo Fail
    PathDirExists = (Len(Dir$(path, vbDirectory)) > 0)
    Exit Function
Fail:
End Function
