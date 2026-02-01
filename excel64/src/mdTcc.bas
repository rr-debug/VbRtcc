Attribute VB_Name = "mdTcc"
'=========================================================================
'
' TinyCC Runtime Compiler for VBA (Excel 64-bit)
'
' Based on TinyCC (Tiny C Compiler) by Fabrice Bellard
' VBA Module by Claude - 2024
'
' This module provides runtime C compilation capabilities for VBA
' using the full TCC compiler (C99 support).
'
' Requirements:
'   - Excel 64-bit
'   - libtcc.dll (64-bit) in the same folder as the workbook or in PATH
'
'=========================================================================
Option Explicit

'=========================================================================
' Windows API Declarations (64-bit compatible)
'=========================================================================

#If VBA7 Then
    Private Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" _
        (ByVal lpLibFileName As String) As LongPtr

    Private Declare PtrSafe Function FreeLibrary Lib "kernel32" _
        (ByVal hLibModule As LongPtr) As Long

    Private Declare PtrSafe Function GetProcAddress Lib "kernel32" _
        (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr

    Private Declare PtrSafe Function GetLastError Lib "kernel32" () As Long

    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

    Private Declare PtrSafe Function lstrlenA Lib "kernel32" _
        (ByVal lpString As LongPtr) As Long

    ' For calling compiled functions
    Private Declare PtrSafe Function CallWindowProc Lib "user32" Alias "CallWindowProcA" _
        (ByVal lpPrevWndFunc As LongPtr, ByVal hWnd As LongPtr, _
         Optional ByVal Msg As LongPtr, Optional ByVal wParam As LongPtr, _
         Optional ByVal lParam As LongPtr) As LongPtr

    ' TCC function pointers
    Private Declare PtrSafe Function tcc_call_new Lib "kernel32" Alias "RtlMoveMemory" _
        (ByRef RetVal As LongPtr, ByVal pFunc As LongPtr, ByVal dummy As Long)

#Else
    ' 32-bit not supported in this version
    #Error "This module requires 64-bit VBA (Excel 64-bit)"
#End If

'=========================================================================
' TCC Output Types
'=========================================================================
Public Const TCC_OUTPUT_MEMORY = 1      ' Output will be run in memory
Public Const TCC_OUTPUT_EXE = 2         ' Executable file
Public Const TCC_OUTPUT_DLL = 4         ' Dynamic library
Public Const TCC_OUTPUT_OBJ = 3         ' Object file
Public Const TCC_OUTPUT_PREPROCESS = 5  ' Only preprocess

'=========================================================================
' Module-level variables
'=========================================================================
Private m_hLibTcc As LongPtr            ' Handle to libtcc.dll
Private m_bInitialized As Boolean       ' Initialization flag

' Function pointers for libtcc API
Private m_pfn_tcc_new As LongPtr
Private m_pfn_tcc_delete As LongPtr
Private m_pfn_tcc_set_lib_path As LongPtr
Private m_pfn_tcc_set_error_func As LongPtr
Private m_pfn_tcc_set_options As LongPtr
Private m_pfn_tcc_add_include_path As LongPtr
Private m_pfn_tcc_add_sysinclude_path As LongPtr
Private m_pfn_tcc_define_symbol As LongPtr
Private m_pfn_tcc_undefine_symbol As LongPtr
Private m_pfn_tcc_add_file As LongPtr
Private m_pfn_tcc_compile_string As LongPtr
Private m_pfn_tcc_set_output_type As LongPtr
Private m_pfn_tcc_add_library_path As LongPtr
Private m_pfn_tcc_add_library As LongPtr
Private m_pfn_tcc_add_symbol As LongPtr
Private m_pfn_tcc_output_file As LongPtr
Private m_pfn_tcc_run As LongPtr
Private m_pfn_tcc_relocate As LongPtr
Private m_pfn_tcc_get_symbol As LongPtr

' Last error message
Private m_sLastError As String

'=========================================================================
' Public Types
'=========================================================================

Public Type TccContext
    pState As LongPtr       ' Pointer to TCCState
    bRelocated As Boolean   ' Whether tcc_relocate has been called
End Type

'=========================================================================
' Initialization / Cleanup
'=========================================================================

Public Function TccInitialize(Optional ByVal sDllPath As String = "") As Boolean
    Dim sPath As String

    ' Already initialized?
    If m_bInitialized And m_hLibTcc <> 0 Then
        TccInitialize = True
        Exit Function
    End If

    ' Determine DLL path
    If sDllPath = "" Then
        ' Try workbook path first
        On Error Resume Next
        sPath = ThisWorkbook.Path & "\libtcc.dll"
        On Error GoTo 0

        If Dir(sPath) = "" Then
            ' Try current directory
            sPath = "libtcc.dll"
        End If
    Else
        sPath = sDllPath
    End If

    ' Load the DLL
    m_hLibTcc = LoadLibrary(sPath)
    If m_hLibTcc = 0 Then
        m_sLastError = "Failed to load libtcc.dll from: " & sPath & _
                       " (Error: " & GetLastError() & ")"
        TccInitialize = False
        Exit Function
    End If

    ' Get all function pointers
    m_pfn_tcc_new = GetProcAddress(m_hLibTcc, "tcc_new")
    m_pfn_tcc_delete = GetProcAddress(m_hLibTcc, "tcc_delete")
    m_pfn_tcc_set_lib_path = GetProcAddress(m_hLibTcc, "tcc_set_lib_path")
    m_pfn_tcc_set_error_func = GetProcAddress(m_hLibTcc, "tcc_set_error_func")
    m_pfn_tcc_set_options = GetProcAddress(m_hLibTcc, "tcc_set_options")
    m_pfn_tcc_add_include_path = GetProcAddress(m_hLibTcc, "tcc_add_include_path")
    m_pfn_tcc_add_sysinclude_path = GetProcAddress(m_hLibTcc, "tcc_add_sysinclude_path")
    m_pfn_tcc_define_symbol = GetProcAddress(m_hLibTcc, "tcc_define_symbol")
    m_pfn_tcc_undefine_symbol = GetProcAddress(m_hLibTcc, "tcc_undefine_symbol")
    m_pfn_tcc_add_file = GetProcAddress(m_hLibTcc, "tcc_add_file")
    m_pfn_tcc_compile_string = GetProcAddress(m_hLibTcc, "tcc_compile_string")
    m_pfn_tcc_set_output_type = GetProcAddress(m_hLibTcc, "tcc_set_output_type")
    m_pfn_tcc_add_library_path = GetProcAddress(m_hLibTcc, "tcc_add_library_path")
    m_pfn_tcc_add_library = GetProcAddress(m_hLibTcc, "tcc_add_library")
    m_pfn_tcc_add_symbol = GetProcAddress(m_hLibTcc, "tcc_add_symbol")
    m_pfn_tcc_output_file = GetProcAddress(m_hLibTcc, "tcc_output_file")
    m_pfn_tcc_run = GetProcAddress(m_hLibTcc, "tcc_run")
    m_pfn_tcc_relocate = GetProcAddress(m_hLibTcc, "tcc_relocate")
    m_pfn_tcc_get_symbol = GetProcAddress(m_hLibTcc, "tcc_get_symbol")

    ' Verify critical functions were found
    If m_pfn_tcc_new = 0 Or m_pfn_tcc_delete = 0 Or _
       m_pfn_tcc_compile_string = 0 Or m_pfn_tcc_relocate = 0 Or _
       m_pfn_tcc_get_symbol = 0 Then
        m_sLastError = "Failed to get required function pointers from libtcc.dll"
        Call FreeLibrary(m_hLibTcc)
        m_hLibTcc = 0
        TccInitialize = False
        Exit Function
    End If

    m_bInitialized = True
    m_sLastError = ""
    TccInitialize = True
End Function

Public Sub TccShutdown()
    If m_hLibTcc <> 0 Then
        Call FreeLibrary(m_hLibTcc)
        m_hLibTcc = 0
    End If
    m_bInitialized = False
End Sub

Public Function TccGetLastError() As String
    TccGetLastError = m_sLastError
End Function

'=========================================================================
' Context Management
'=========================================================================

Public Function TccNew() As TccContext
    Dim ctx As TccContext

    If Not m_bInitialized Then
        If Not TccInitialize() Then
            m_sLastError = "TCC not initialized"
            Exit Function
        End If
    End If

    ' Call tcc_new()
    ctx.pState = pvCallTccNew()

    If ctx.pState = 0 Then
        m_sLastError = "tcc_new() returned NULL"
    Else
        ' Set output to memory by default
        Call pvCallTccSetOutputType(ctx.pState, TCC_OUTPUT_MEMORY)
    End If

    ctx.bRelocated = False
    TccNew = ctx
End Function

Public Sub TccDelete(ByRef ctx As TccContext)
    If ctx.pState <> 0 Then
        Call pvCallTccDelete(ctx.pState)
        ctx.pState = 0
        ctx.bRelocated = False
    End If
End Sub

'=========================================================================
' Compilation Functions
'=========================================================================

Public Function TccCompileString(ByRef ctx As TccContext, ByVal sSource As String) As Boolean
    Dim bSource() As Byte
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccCompileString = False
        Exit Function
    End If

    If ctx.bRelocated Then
        m_sLastError = "Context already relocated. Create a new context to compile more code."
        TccCompileString = False
        Exit Function
    End If

    ' Convert to null-terminated ANSI string
    bSource = StrConv(sSource & vbNullChar, vbFromUnicode)

    ' Call tcc_compile_string
    lResult = pvCallTccCompileString(ctx.pState, VarPtr(bSource(0)))

    If lResult < 0 Then
        m_sLastError = "Compilation failed (error code: " & lResult & ")"
        TccCompileString = False
    Else
        TccCompileString = True
    End If
End Function

Public Function TccRelocate(ByRef ctx As TccContext) As Boolean
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccRelocate = False
        Exit Function
    End If

    If ctx.bRelocated Then
        TccRelocate = True
        Exit Function
    End If

    ' Call tcc_relocate
    lResult = pvCallTccRelocate(ctx.pState)

    If lResult < 0 Then
        m_sLastError = "Relocation failed (error code: " & lResult & ")"
        TccRelocate = False
    Else
        ctx.bRelocated = True
        TccRelocate = True
    End If
End Function

Public Function TccGetSymbol(ByRef ctx As TccContext, ByVal sName As String) As LongPtr
    Dim bName() As Byte

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccGetSymbol = 0
        Exit Function
    End If

    If Not ctx.bRelocated Then
        ' Auto-relocate if needed
        If Not TccRelocate(ctx) Then
            TccGetSymbol = 0
            Exit Function
        End If
    End If

    ' Convert to null-terminated ANSI string
    bName = StrConv(sName & vbNullChar, vbFromUnicode)

    ' Call tcc_get_symbol
    TccGetSymbol = pvCallTccGetSymbol(ctx.pState, VarPtr(bName(0)))

    If TccGetSymbol = 0 Then
        m_sLastError = "Symbol not found: " & sName
    End If
End Function

'=========================================================================
' Configuration Functions
'=========================================================================

Public Function TccSetOptions(ByRef ctx As TccContext, ByVal sOptions As String) As Boolean
    Dim bOptions() As Byte
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccSetOptions = False
        Exit Function
    End If

    bOptions = StrConv(sOptions & vbNullChar, vbFromUnicode)
    lResult = pvCallTccSetOptions(ctx.pState, VarPtr(bOptions(0)))
    TccSetOptions = (lResult >= 0)
End Function

Public Function TccAddIncludePath(ByRef ctx As TccContext, ByVal sPath As String) As Boolean
    Dim bPath() As Byte
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccAddIncludePath = False
        Exit Function
    End If

    bPath = StrConv(sPath & vbNullChar, vbFromUnicode)
    lResult = pvCallTccAddIncludePath(ctx.pState, VarPtr(bPath(0)))
    TccAddIncludePath = (lResult >= 0)
End Function

Public Function TccAddLibraryPath(ByRef ctx As TccContext, ByVal sPath As String) As Boolean
    Dim bPath() As Byte
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccAddLibraryPath = False
        Exit Function
    End If

    bPath = StrConv(sPath & vbNullChar, vbFromUnicode)
    lResult = pvCallTccAddLibraryPath(ctx.pState, VarPtr(bPath(0)))
    TccAddLibraryPath = (lResult >= 0)
End Function

Public Function TccAddLibrary(ByRef ctx As TccContext, ByVal sLibName As String) As Boolean
    Dim bLib() As Byte
    Dim lResult As Long

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccAddLibrary = False
        Exit Function
    End If

    bLib = StrConv(sLibName & vbNullChar, vbFromUnicode)
    lResult = pvCallTccAddLibrary(ctx.pState, VarPtr(bLib(0)))
    TccAddLibrary = (lResult >= 0)
End Function

Public Function TccDefineSymbol(ByRef ctx As TccContext, ByVal sSym As String, _
                                 Optional ByVal sValue As String = "") As Boolean
    Dim bSym() As Byte
    Dim bVal() As Byte
    Dim pVal As LongPtr

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccDefineSymbol = False
        Exit Function
    End If

    bSym = StrConv(sSym & vbNullChar, vbFromUnicode)

    If sValue <> "" Then
        bVal = StrConv(sValue & vbNullChar, vbFromUnicode)
        pVal = VarPtr(bVal(0))
    Else
        pVal = 0
    End If

    Call pvCallTccDefineSymbol(ctx.pState, VarPtr(bSym(0)), pVal)
    TccDefineSymbol = True
End Function

Public Function TccSetLibPath(ByRef ctx As TccContext, ByVal sPath As String) As Boolean
    Dim bPath() As Byte

    If ctx.pState = 0 Then
        m_sLastError = "Invalid context (NULL state)"
        TccSetLibPath = False
        Exit Function
    End If

    bPath = StrConv(sPath & vbNullChar, vbFromUnicode)
    Call pvCallTccSetLibPath(ctx.pState, VarPtr(bPath(0)))
    TccSetLibPath = True
End Function

'=========================================================================
' High-Level Helper Functions
'=========================================================================

' Compile and get a function pointer in one call
Public Function TccCompileAndGetSymbol(ByVal sSource As String, ByVal sSymbol As String, _
                                        ByRef ctx As TccContext) As LongPtr
    ctx = TccNew()
    If ctx.pState = 0 Then
        TccCompileAndGetSymbol = 0
        Exit Function
    End If

    If Not TccCompileString(ctx, sSource) Then
        Call TccDelete(ctx)
        TccCompileAndGetSymbol = 0
        Exit Function
    End If

    TccCompileAndGetSymbol = TccGetSymbol(ctx, sSymbol)

    If TccCompileAndGetSymbol = 0 Then
        Call TccDelete(ctx)
    End If
End Function

' Call a compiled function with no arguments, returning LongPtr
Public Function TccCallFunc0(ByVal pfn As LongPtr) As LongPtr
    If pfn = 0 Then
        m_sLastError = "NULL function pointer"
        TccCallFunc0 = 0
        Exit Function
    End If
    TccCallFunc0 = CallWindowProc(pfn, 0, 0, 0, 0)
End Function

' Call a compiled function with 1 LongPtr argument
Public Function TccCallFunc1(ByVal pfn As LongPtr, ByVal arg1 As LongPtr) As LongPtr
    If pfn = 0 Then
        m_sLastError = "NULL function pointer"
        TccCallFunc1 = 0
        Exit Function
    End If
    TccCallFunc1 = CallWindowProc(pfn, arg1, 0, 0, 0)
End Function

' Call a compiled function with 2 LongPtr arguments
Public Function TccCallFunc2(ByVal pfn As LongPtr, ByVal arg1 As LongPtr, ByVal arg2 As LongPtr) As LongPtr
    If pfn = 0 Then
        m_sLastError = "NULL function pointer"
        TccCallFunc2 = 0
        Exit Function
    End If
    TccCallFunc2 = CallWindowProc(pfn, arg1, arg2, 0, 0)
End Function

' Call a compiled function with 3 LongPtr arguments
Public Function TccCallFunc3(ByVal pfn As LongPtr, ByVal arg1 As LongPtr, _
                              ByVal arg2 As LongPtr, ByVal arg3 As LongPtr) As LongPtr
    If pfn = 0 Then
        m_sLastError = "NULL function pointer"
        TccCallFunc3 = 0
        Exit Function
    End If
    TccCallFunc3 = CallWindowProc(pfn, arg1, arg2, arg3, 0)
End Function

' Call a compiled function with 4 LongPtr arguments
Public Function TccCallFunc4(ByVal pfn As LongPtr, ByVal arg1 As LongPtr, _
                              ByVal arg2 As LongPtr, ByVal arg3 As LongPtr, _
                              ByVal arg4 As LongPtr) As LongPtr
    If pfn = 0 Then
        m_sLastError = "NULL function pointer"
        TccCallFunc4 = 0
        Exit Function
    End If
    TccCallFunc4 = CallWindowProc(pfn, arg1, arg2, arg3, arg4)
End Function

'=========================================================================
' Private Helper Functions - TCC API Wrappers using DispCallFunc
'=========================================================================

#If VBA7 Then
    Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" _
        (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, _
         ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, _
         ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
#End If

Private Const CC_CDECL = 1

Private Function pvCallTccNew() As LongPtr
    Dim vResult As Variant
    Dim hr As Long

    hr = DispCallFunc(0, m_pfn_tcc_new, CC_CDECL, vbLongLong, 0, ByVal 0&, ByVal 0&, vResult)
    If hr = 0 Then
        pvCallTccNew = CLngLng(vResult)
    Else
        pvCallTccNew = 0
    End If
End Function

Private Sub pvCallTccDelete(ByVal pState As LongPtr)
    Dim vResult As Variant
    Dim vt(0) As Integer
    Dim args(0) As LongPtr

    vt(0) = vbLongLong
    args(0) = pState

    Call DispCallFunc(0, m_pfn_tcc_delete, CC_CDECL, vbEmpty, 1, vt(0), args(0), vResult)
End Sub

Private Sub pvCallTccSetLibPath(ByVal pState As LongPtr, ByVal pPath As LongPtr)
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pPath

    Call DispCallFunc(0, m_pfn_tcc_set_lib_path, CC_CDECL, vbEmpty, 2, vt(0), args(0), vResult)
End Sub

Private Function pvCallTccSetOptions(ByVal pState As LongPtr, ByVal pOptions As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pOptions

    If DispCallFunc(0, m_pfn_tcc_set_options, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccSetOptions = CLng(vResult)
    Else
        pvCallTccSetOptions = -1
    End If
End Function

Private Function pvCallTccAddIncludePath(ByVal pState As LongPtr, ByVal pPath As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pPath

    If DispCallFunc(0, m_pfn_tcc_add_include_path, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccAddIncludePath = CLng(vResult)
    Else
        pvCallTccAddIncludePath = -1
    End If
End Function

Private Function pvCallTccAddLibraryPath(ByVal pState As LongPtr, ByVal pPath As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pPath

    If DispCallFunc(0, m_pfn_tcc_add_library_path, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccAddLibraryPath = CLng(vResult)
    Else
        pvCallTccAddLibraryPath = -1
    End If
End Function

Private Function pvCallTccAddLibrary(ByVal pState As LongPtr, ByVal pLib As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pLib

    If DispCallFunc(0, m_pfn_tcc_add_library, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccAddLibrary = CLng(vResult)
    Else
        pvCallTccAddLibrary = -1
    End If
End Function

Private Sub pvCallTccDefineSymbol(ByVal pState As LongPtr, ByVal pSym As LongPtr, ByVal pVal As LongPtr)
    Dim vResult As Variant
    Dim vt(2) As Integer
    Dim args(2) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pSym
    vt(2) = vbLongLong: args(2) = pVal

    Call DispCallFunc(0, m_pfn_tcc_define_symbol, CC_CDECL, vbEmpty, 3, vt(0), args(0), vResult)
End Sub

Private Function pvCallTccSetOutputType(ByVal pState As LongPtr, ByVal lOutputType As Long) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLong:     args(1) = lOutputType

    If DispCallFunc(0, m_pfn_tcc_set_output_type, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccSetOutputType = CLng(vResult)
    Else
        pvCallTccSetOutputType = -1
    End If
End Function

Private Function pvCallTccCompileString(ByVal pState As LongPtr, ByVal pSource As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pSource

    If DispCallFunc(0, m_pfn_tcc_compile_string, CC_CDECL, vbLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccCompileString = CLng(vResult)
    Else
        pvCallTccCompileString = -1
    End If
End Function

Private Function pvCallTccRelocate(ByVal pState As LongPtr) As Long
    Dim vResult As Variant
    Dim vt(0) As Integer
    Dim args(0) As LongPtr

    vt(0) = vbLongLong
    args(0) = pState

    If DispCallFunc(0, m_pfn_tcc_relocate, CC_CDECL, vbLong, 1, vt(0), args(0), vResult) = 0 Then
        pvCallTccRelocate = CLng(vResult)
    Else
        pvCallTccRelocate = -1
    End If
End Function

Private Function pvCallTccGetSymbol(ByVal pState As LongPtr, ByVal pName As LongPtr) As LongPtr
    Dim vResult As Variant
    Dim vt(1) As Integer
    Dim args(1) As LongPtr

    vt(0) = vbLongLong: args(0) = pState
    vt(1) = vbLongLong: args(1) = pName

    If DispCallFunc(0, m_pfn_tcc_get_symbol, CC_CDECL, vbLongLong, 2, vt(0), args(0), vResult) = 0 Then
        pvCallTccGetSymbol = CLngLng(vResult)
    Else
        pvCallTccGetSymbol = 0
    End If
End Function
