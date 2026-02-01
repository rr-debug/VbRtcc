Attribute VB_Name = "mdTccExamples"
'=========================================================================
'
' TinyCC Examples for VBA (Excel 64-bit)
'
' Demonstration of various use cases for runtime C compilation
'
'=========================================================================
Option Explicit

'=========================================================================
' Example 1: Simple function - Add two numbers
'=========================================================================
Public Sub Example_AddNumbers()
    Dim ctx As TccContext
    Dim pfnAdd As LongPtr
    Dim result As LongPtr

    Dim sCode As String
    sCode = _
        "long long add(long long a, long long b) {" & vbCrLf & _
        "    return a + b;" & vbCrLf & _
        "}"

    ' Compile and get function pointer
    pfnAdd = TccCompileAndGetSymbol(sCode, "add", ctx)

    If pfnAdd = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    ' Call the function: add(10, 32)
    result = TccCallFunc2(pfnAdd, 10, 32)

    MsgBox "10 + 32 = " & result, vbInformation, "TCC Example: Add"

    ' Cleanup
    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 2: Factorial calculation
'=========================================================================
Public Sub Example_Factorial()
    Dim ctx As TccContext
    Dim pfnFactorial As LongPtr
    Dim result As LongPtr
    Dim n As Long

    Dim sCode As String
    sCode = _
        "long long factorial(long long n) {" & vbCrLf & _
        "    if (n <= 1) return 1;" & vbCrLf & _
        "    return n * factorial(n - 1);" & vbCrLf & _
        "}"

    pfnFactorial = TccCompileAndGetSymbol(sCode, "factorial", ctx)

    If pfnFactorial = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    n = 10
    result = TccCallFunc1(pfnFactorial, CLngLng(n))

    MsgBox n & "! = " & result, vbInformation, "TCC Example: Factorial"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 3: Fibonacci sequence
'=========================================================================
Public Sub Example_Fibonacci()
    Dim ctx As TccContext
    Dim pfnFib As LongPtr
    Dim i As Long
    Dim sResult As String

    Dim sCode As String
    sCode = _
        "long long fib(long long n) {" & vbCrLf & _
        "    if (n <= 1) return n;" & vbCrLf & _
        "    long long a = 0, b = 1, c;" & vbCrLf & _
        "    for (long long i = 2; i <= n; i++) {" & vbCrLf & _
        "        c = a + b;" & vbCrLf & _
        "        a = b;" & vbCrLf & _
        "        b = c;" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return b;" & vbCrLf & _
        "}"

    pfnFib = TccCompileAndGetSymbol(sCode, "fib", ctx)

    If pfnFib = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    sResult = "Fibonacci sequence:" & vbCrLf
    For i = 0 To 15
        sResult = sResult & "fib(" & i & ") = " & TccCallFunc1(pfnFib, CLngLng(i)) & vbCrLf
    Next i

    MsgBox sResult, vbInformation, "TCC Example: Fibonacci"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 4: Prime number check
'=========================================================================
Public Sub Example_IsPrime()
    Dim ctx As TccContext
    Dim pfnIsPrime As LongPtr
    Dim i As Long
    Dim sResult As String

    Dim sCode As String
    sCode = _
        "int is_prime(long long n) {" & vbCrLf & _
        "    if (n <= 1) return 0;" & vbCrLf & _
        "    if (n <= 3) return 1;" & vbCrLf & _
        "    if (n % 2 == 0 || n % 3 == 0) return 0;" & vbCrLf & _
        "    for (long long i = 5; i * i <= n; i += 6) {" & vbCrLf & _
        "        if (n % i == 0 || n % (i + 2) == 0) return 0;" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return 1;" & vbCrLf & _
        "}"

    pfnIsPrime = TccCompileAndGetSymbol(sCode, "is_prime", ctx)

    If pfnIsPrime = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    sResult = "Prime numbers from 1 to 50:" & vbCrLf
    For i = 1 To 50
        If TccCallFunc1(pfnIsPrime, CLngLng(i)) <> 0 Then
            sResult = sResult & i & " "
        End If
    Next i

    MsgBox sResult, vbInformation, "TCC Example: Prime Numbers"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 5: Array processing - Sum of array elements
'=========================================================================
Public Sub Example_ArraySum()
    Dim ctx As TccContext
    Dim pfnSum As LongPtr
    Dim result As LongPtr
    Dim arr(0 To 9) As LongLng
    Dim i As Long

    ' Initialize array
    For i = 0 To 9
        arr(i) = CLngLng((i + 1) * 10)  ' 10, 20, 30, ..., 100
    Next i

    Dim sCode As String
    sCode = _
        "long long array_sum(long long *arr, long long count) {" & vbCrLf & _
        "    long long sum = 0;" & vbCrLf & _
        "    for (long long i = 0; i < count; i++) {" & vbCrLf & _
        "        sum += arr[i];" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return sum;" & vbCrLf & _
        "}"

    pfnSum = TccCompileAndGetSymbol(sCode, "array_sum", ctx)

    If pfnSum = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    ' Call with pointer to array and count
    result = TccCallFunc2(pfnSum, VarPtr(arr(0)), 10)

    MsgBox "Sum of [10,20,30,40,50,60,70,80,90,100] = " & result, _
           vbInformation, "TCC Example: Array Sum"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 6: String length (working with C strings)
'=========================================================================
Public Sub Example_StringLength()
    Dim ctx As TccContext
    Dim pfnStrLen As LongPtr
    Dim result As LongPtr
    Dim sTest As String
    Dim bTest() As Byte

    sTest = "Hello from VBA to TCC!"
    bTest = StrConv(sTest & vbNullChar, vbFromUnicode)

    Dim sCode As String
    sCode = _
        "long long my_strlen(char *s) {" & vbCrLf & _
        "    long long len = 0;" & vbCrLf & _
        "    while (*s++) len++;" & vbCrLf & _
        "    return len;" & vbCrLf & _
        "}"

    pfnStrLen = TccCompileAndGetSymbol(sCode, "my_strlen", ctx)

    If pfnStrLen = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    result = TccCallFunc1(pfnStrLen, VarPtr(bTest(0)))

    MsgBox "String: """ & sTest & """" & vbCrLf & _
           "Length: " & result & " characters", _
           vbInformation, "TCC Example: String Length"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 7: Bubble sort
'=========================================================================
Public Sub Example_BubbleSort()
    Dim ctx As TccContext
    Dim pfnSort As LongPtr
    Dim arr(0 To 9) As LongLng
    Dim i As Long
    Dim sBefore As String, sAfter As String

    ' Initialize array with random-ish values
    arr(0) = 64: arr(1) = 34: arr(2) = 25: arr(3) = 12: arr(4) = 22
    arr(5) = 11: arr(6) = 90: arr(7) = 42: arr(8) = 7: arr(9) = 55

    sBefore = "Before: "
    For i = 0 To 9
        sBefore = sBefore & arr(i) & " "
    Next i

    Dim sCode As String
    sCode = _
        "void bubble_sort(long long *arr, long long n) {" & vbCrLf & _
        "    for (long long i = 0; i < n - 1; i++) {" & vbCrLf & _
        "        for (long long j = 0; j < n - i - 1; j++) {" & vbCrLf & _
        "            if (arr[j] > arr[j + 1]) {" & vbCrLf & _
        "                long long temp = arr[j];" & vbCrLf & _
        "                arr[j] = arr[j + 1];" & vbCrLf & _
        "                arr[j + 1] = temp;" & vbCrLf & _
        "            }" & vbCrLf & _
        "        }" & vbCrLf & _
        "    }" & vbCrLf & _
        "}"

    pfnSort = TccCompileAndGetSymbol(sCode, "bubble_sort", ctx)

    If pfnSort = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    ' Sort the array
    Call TccCallFunc2(pfnSort, VarPtr(arr(0)), 10)

    sAfter = "After:  "
    For i = 0 To 9
        sAfter = sAfter & arr(i) & " "
    Next i

    MsgBox sBefore & vbCrLf & sAfter, vbInformation, "TCC Example: Bubble Sort"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 8: Multiple functions in one compilation
'=========================================================================
Public Sub Example_MultipleFunctions()
    Dim ctx As TccContext
    Dim pfnAdd As LongPtr
    Dim pfnMul As LongPtr
    Dim pfnCalc As LongPtr

    Dim sCode As String
    sCode = _
        "long long add(long long a, long long b) {" & vbCrLf & _
        "    return a + b;" & vbCrLf & _
        "}" & vbCrLf & _
        "" & vbCrLf & _
        "long long mul(long long a, long long b) {" & vbCrLf & _
        "    return a * b;" & vbCrLf & _
        "}" & vbCrLf & _
        "" & vbCrLf & _
        "long long calc(long long a, long long b, long long c) {" & vbCrLf & _
        "    return add(mul(a, b), c);" & vbCrLf & _
        "}"

    ' Create context and compile
    ctx = TccNew()
    If ctx.pState = 0 Then
        MsgBox "Failed to create TCC context", vbCritical
        Exit Sub
    End If

    If Not TccCompileString(ctx, sCode) Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Call TccDelete(ctx)
        Exit Sub
    End If

    ' Get all function pointers
    pfnAdd = TccGetSymbol(ctx, "add")
    pfnMul = TccGetSymbol(ctx, "mul")
    pfnCalc = TccGetSymbol(ctx, "calc")

    If pfnAdd = 0 Or pfnMul = 0 Or pfnCalc = 0 Then
        MsgBox "Failed to get symbols", vbCritical
        Call TccDelete(ctx)
        Exit Sub
    End If

    Dim sResult As String
    sResult = "Multiple functions example:" & vbCrLf & vbCrLf
    sResult = sResult & "add(5, 3) = " & TccCallFunc2(pfnAdd, 5, 3) & vbCrLf
    sResult = sResult & "mul(4, 7) = " & TccCallFunc2(pfnMul, 4, 7) & vbCrLf
    sResult = sResult & "calc(2, 3, 10) = add(mul(2,3), 10) = " & TccCallFunc3(pfnCalc, 2, 3, 10)

    MsgBox sResult, vbInformation, "TCC Example: Multiple Functions"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 9: GCD (Greatest Common Divisor) using Euclidean algorithm
'=========================================================================
Public Sub Example_GCD()
    Dim ctx As TccContext
    Dim pfnGcd As LongPtr

    Dim sCode As String
    sCode = _
        "long long gcd(long long a, long long b) {" & vbCrLf & _
        "    while (b != 0) {" & vbCrLf & _
        "        long long t = b;" & vbCrLf & _
        "        b = a % b;" & vbCrLf & _
        "        a = t;" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return a;" & vbCrLf & _
        "}"

    pfnGcd = TccCompileAndGetSymbol(sCode, "gcd", ctx)

    If pfnGcd = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    Dim sResult As String
    sResult = "GCD Examples:" & vbCrLf & vbCrLf
    sResult = sResult & "gcd(48, 18) = " & TccCallFunc2(pfnGcd, 48, 18) & vbCrLf
    sResult = sResult & "gcd(100, 35) = " & TccCallFunc2(pfnGcd, 100, 35) & vbCrLf
    sResult = sResult & "gcd(1071, 462) = " & TccCallFunc2(pfnGcd, 1071, 462)

    MsgBox sResult, vbInformation, "TCC Example: GCD"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Example 10: Performance test - Count primes
'=========================================================================
Public Sub Example_PerformanceTest()
    Dim ctx As TccContext
    Dim pfnCountPrimes As LongPtr
    Dim result As LongPtr
    Dim startTime As Double, endTime As Double
    Dim limit As LongLng

    limit = 100000

    Dim sCode As String
    sCode = _
        "int is_prime(long long n) {" & vbCrLf & _
        "    if (n <= 1) return 0;" & vbCrLf & _
        "    if (n <= 3) return 1;" & vbCrLf & _
        "    if (n % 2 == 0 || n % 3 == 0) return 0;" & vbCrLf & _
        "    for (long long i = 5; i * i <= n; i += 6) {" & vbCrLf & _
        "        if (n % i == 0 || n % (i + 2) == 0) return 0;" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return 1;" & vbCrLf & _
        "}" & vbCrLf & _
        "" & vbCrLf & _
        "long long count_primes(long long limit) {" & vbCrLf & _
        "    long long count = 0;" & vbCrLf & _
        "    for (long long i = 2; i <= limit; i++) {" & vbCrLf & _
        "        if (is_prime(i)) count++;" & vbCrLf & _
        "    }" & vbCrLf & _
        "    return count;" & vbCrLf & _
        "}"

    pfnCountPrimes = TccCompileAndGetSymbol(sCode, "count_primes", ctx)

    If pfnCountPrimes = 0 Then
        MsgBox "Compilation failed: " & TccGetLastError(), vbCritical
        Exit Sub
    End If

    ' Time the execution
    startTime = Timer
    result = TccCallFunc1(pfnCountPrimes, limit)
    endTime = Timer

    MsgBox "Found " & result & " prime numbers between 1 and " & limit & vbCrLf & _
           "Time: " & Format((endTime - startTime) * 1000, "0.00") & " ms", _
           vbInformation, "TCC Example: Performance Test"

    Call TccDelete(ctx)
End Sub

'=========================================================================
' Run all examples
'=========================================================================
Public Sub RunAllExamples()
    MsgBox "Running all TCC examples..." & vbCrLf & vbCrLf & _
           "Click OK to start.", vbInformation, "TCC Examples"

    Call Example_AddNumbers
    Call Example_Factorial
    Call Example_Fibonacci
    Call Example_IsPrime
    Call Example_ArraySum
    Call Example_StringLength
    Call Example_BubbleSort
    Call Example_MultipleFunctions
    Call Example_GCD
    Call Example_PerformanceTest

    ' Cleanup
    Call TccShutdown

    MsgBox "All examples completed!", vbInformation, "TCC Examples"
End Sub
