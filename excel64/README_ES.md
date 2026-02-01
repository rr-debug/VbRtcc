# TinyCC para VBA Excel (32-bit y 64-bit)

Este proyecto permite compilar y ejecutar código C en tiempo de ejecución desde VBA en Excel, utilizando el compilador TinyCC (TCC) completo con soporte C99.

## Características

- **Soporte dual**: Excel 32-bit y 64-bit
- **C99 completo**: Usa TCC en lugar del limitado OTCC
- **JIT Compiler**: Compila y ejecuta código C directamente
- **Fuentes incluidas**: Todo el código fuente de TCC incluido para compilar las DLLs
- **API limpia**: Funciones simples para compilar, obtener símbolos y llamar funciones

## Requisitos

- **Windows** (32-bit o 64-bit)
- **Excel** (32-bit o 64-bit)
- **Compilador** para generar las DLLs:
  - MinGW/MinGW-w64 (recomendado)
  - O TCC precompilado

## Estructura del Proyecto

```
excel64/
├── bin/                    # DLLs compiladas (libtcc32.dll, libtcc64.dll)
├── src/
│   ├── mdTcc.bas          # Módulo principal VBA (32/64-bit)
│   └── mdTccExamples.bas  # Ejemplos de uso
├── tcc_src/               # Código fuente de TCC (para compilar DLLs)
│   ├── libtcc.c           # Archivo principal
│   ├── libtcc.h           # Header público
│   ├── tcc.h              # Header interno
│   ├── tccgen.c           # Generador de código
│   ├── tccpp.c            # Preprocesador
│   ├── tccpe.c            # Formato PE (Windows)
│   ├── tccrun.c           # Ejecución en memoria
│   ├── i386-gen.c         # Generador x86 (32-bit)
│   ├── x86_64-gen.c       # Generador x64 (64-bit)
│   └── ...                # Otros archivos necesarios
├── build_libtcc.bat       # Script de compilación
└── README_ES.md           # Esta documentación
```

## Instalación

### Paso 1: Compilar las DLLs

Abre una terminal con MinGW/MinGW-w64 en el PATH y ejecuta:

```cmd
cd excel64

REM Para Excel 64-bit:
build_libtcc.bat 64 gcc

REM Para Excel 32-bit:
build_libtcc.bat 32 gcc

REM Para ambas versiones:
build_libtcc.bat all gcc
```

Las DLLs se crean en el directorio `bin/`:
- `libtcc32.dll` - Para Excel 32-bit
- `libtcc64.dll` - Para Excel 64-bit

### Paso 2: Configurar Excel

1. **Copia la DLL apropiada** a la misma carpeta donde guardarás tu archivo Excel:
   - Excel 32-bit → `libtcc32.dll`
   - Excel 64-bit → `libtcc64.dll`

2. **Abre Excel** y crea un nuevo libro (.xlsm)

3. **Importa los módulos VBA** (Alt+F11 → Archivo → Importar):
   - `src/mdTcc.bas`
   - `src/mdTccExamples.bas`

4. **Guarda** como `.xlsm` (Libro habilitado para macros)

## Uso Básico

### Ejemplo Simple

```vba
Sub MiPrimeraFuncionC()
    Dim ctx As TccContext
    Dim pfnAdd As LongPtr  ' o Long en 32-bit
    Dim result As LongPtr

    ' Código C a compilar
    Dim sCode As String
    sCode = "int add(int a, int b) { return a + b; }"

    ' Compilar y obtener puntero a función
    pfnAdd = TccCompileAndGetSymbol(sCode, "add", ctx)

    If pfnAdd = 0 Then
        MsgBox "Error: " & TccGetLastError()
        Exit Sub
    End If

    ' Llamar la función
    result = TccCallFunc2(pfnAdd, 10, 32)
    MsgBox "10 + 32 = " & result

    ' Limpiar
    Call TccDelete(ctx)
End Sub
```

### Uso de JIT (Just-In-Time)

El modo JIT permite compilar y ejecutar código en una sola llamada:

```vba
Sub EjemploJIT()
    Dim result As LongPtr

    ' JIT: Compilar y llamar función con 2 argumentos
    result = TccJitCall2( _
        "int multiply(int a, int b) { return a * b; }", _
        "multiply", _
        7, 6)

    MsgBox "7 * 6 = " & result  ' Resultado: 42
End Sub

Sub EjemploJITConMain()
    Dim exitCode As Long

    ' JIT: Compilar y ejecutar main()
    exitCode = TccJitRun( _
        "int main() { return 42; }")

    MsgBox "Exit code: " & exitCode  ' Resultado: 42
End Sub
```

## API Reference

### Funciones de Inicialización

| Función | Descripción |
|---------|-------------|
| `TccInitialize(sDllPath, sTccBasePath)` | Inicializa TCC (carga la DLL) |
| `TccShutdown()` | Libera recursos de TCC |
| `TccIsInitialized()` | Verifica si TCC está inicializado |
| `TccIs64Bit()` | Retorna True si es 64-bit |
| `TccGetArchitecture()` | Retorna "x86" o "x64" |

### Funciones de Contexto

| Función | Descripción |
|---------|-------------|
| `TccNew()` | Crea un nuevo contexto de compilación |
| `TccDelete(ctx)` | Libera un contexto |

### Funciones de Compilación

| Función | Descripción |
|---------|-------------|
| `TccCompileString(ctx, sSource)` | Compila código C desde string |
| `TccCompileFile(ctx, sFilePath)` | Compila código C desde archivo |
| `TccRelocate(ctx)` | Reubica el código compilado |
| `TccGetSymbol(ctx, sName)` | Obtiene puntero a función/variable |
| `TccGetLastError()` | Obtiene el último mensaje de error |

### Funciones JIT (Just-In-Time)

| Función | Descripción |
|---------|-------------|
| `TccJitRun(sSource, sArgs)` | Compila y ejecuta main() |
| `TccJitCall0(sSource, sFuncName)` | Compila y llama función sin args |
| `TccJitCall1(sSource, sFuncName, arg1)` | Compila y llama función con 1 arg |
| `TccJitCall2(sSource, sFuncName, arg1, arg2)` | Compila y llama función con 2 args |

### Funciones de Configuración

| Función | Descripción |
|---------|-------------|
| `TccSetOptions(ctx, sOptions)` | Establece opciones de compilación |
| `TccAddIncludePath(ctx, sPath)` | Añade ruta de includes |
| `TccAddLibraryPath(ctx, sPath)` | Añade ruta de bibliotecas |
| `TccAddLibrary(ctx, sLib)` | Añade una biblioteca |
| `TccDefineSymbol(ctx, sSym, sVal)` | Define una macro |
| `TccSetLibPath(ctx, sPath)` | Establece directorio base de TCC |
| `TccSetOutputType(ctx, lType)` | Establece tipo de salida |
| `TccOutputFile(ctx, sPath)` | Genera archivo de salida |
| `TccAddSymbol(ctx, sName, pValue)` | Añade símbolo externo |

### Funciones para Llamar Código Compilado

| Función | Argumentos |
|---------|------------|
| `TccCallFunc0(pfn)` | 0 argumentos |
| `TccCallFunc1(pfn, arg1)` | 1 argumento |
| `TccCallFunc2(pfn, arg1, arg2)` | 2 argumentos |
| `TccCallFunc3(pfn, arg1, arg2, arg3)` | 3 argumentos |
| `TccCallFunc4(pfn, arg1, arg2, arg3, arg4)` | 4 argumentos |

### Función de Alto Nivel

```vba
pfn = TccCompileAndGetSymbol(sSource, sSymbol, ctx)
```

## Constantes de Tipo de Salida

```vba
TCC_OUTPUT_MEMORY = 1      ' Ejecución en memoria (default)
TCC_OUTPUT_EXE = 2         ' Archivo ejecutable
TCC_OUTPUT_DLL = 4         ' Biblioteca dinámica
TCC_OUTPUT_OBJ = 3         ' Archivo objeto
TCC_OUTPUT_PREPROCESS = 5  ' Solo preprocesar
```

## Ejemplos Incluidos

El módulo `mdTccExamples.bas` incluye 10 ejemplos:

1. **Example_AddNumbers** - Suma de dos números
2. **Example_Factorial** - Cálculo de factorial (recursivo)
3. **Example_Fibonacci** - Secuencia de Fibonacci
4. **Example_IsPrime** - Verificación de números primos
5. **Example_ArraySum** - Suma de elementos de array
6. **Example_StringLength** - Longitud de cadena C
7. **Example_BubbleSort** - Ordenamiento burbuja
8. **Example_MultipleFunctions** - Múltiples funciones en una compilación
9. **Example_GCD** - Máximo común divisor
10. **Example_PerformanceTest** - Test de rendimiento

Ejecuta `RunAllExamples` para probar todos.

## Diferencias entre 32-bit y 64-bit

### Tipos de Datos en VBA

| VBA 32-bit | VBA 64-bit | Uso |
|------------|------------|-----|
| `Long` | `LongPtr` | Punteros |
| `Long` | `LongLng` | Enteros 64-bit |

### Tipos de Datos en C

| C 32-bit | C 64-bit | Tamaño |
|----------|----------|--------|
| `int` | `int` | 4 bytes |
| `long` | `long` | 4 bytes (Windows) |
| `long long` | `long long` | 8 bytes |
| `void*` | `void*` | 4/8 bytes |

### Recomendación

Para código portable entre 32 y 64 bits, usa:
- En C: `int` para valores, `long long` para enteros grandes
- En VBA: `LongPtr` para punteros (funciona en ambas versiones)

## Solución de Problemas

### "Failed to load libtcc32.dll / libtcc64.dll"

1. Verifica que la DLL correcta esté en la carpeta del Excel
2. Excel 32-bit necesita `libtcc32.dll`
3. Excel 64-bit necesita `libtcc64.dll`
4. Puedes verificar tu versión de Excel: `?TccGetArchitecture()` en Immediate Window

### "Compilation failed"

1. Verifica la sintaxis del código C
2. Usa `TccGetLastError()` para ver el error específico
3. Asegúrate de que no falten includes necesarios

### Error al llamar funciones

1. Verifica que el número de argumentos coincida
2. Usa los tipos de datos correctos (Long/LongPtr)
3. Verifica que el puntero de función no sea 0

### La DLL no se encuentra aunque está en la carpeta

1. Asegúrate de que la DLL sea de la arquitectura correcta
2. Instala Visual C++ Redistributable si es necesario
3. Verifica permisos de la carpeta

## Compilación de las DLLs

### Requisitos

- **MinGW** (32-bit) para libtcc32.dll
- **MinGW-w64** (64-bit) para libtcc64.dll
- O **TCC** ya compilado

### Comandos de Compilación Manual

```cmd
REM 32-bit con GCC
gcc -m32 -O2 -shared -o libtcc32.dll tcc_src/libtcc.c ^
    -DTCC_TARGET_PE -DTCC_TARGET_I386 -DLIBTCC_AS_DLL -DONE_SOURCE=1 -Itcc_src -s

REM 64-bit con GCC
gcc -m64 -O2 -shared -o libtcc64.dll tcc_src/libtcc.c ^
    -DTCC_TARGET_PE -DTCC_TARGET_X86_64 -DLIBTCC_AS_DLL -DONE_SOURCE=1 -Itcc_src -s
```

## Licencia

- TinyCC está bajo la licencia **GNU LGPL**
- Este módulo VBA se proporciona bajo la misma licencia
- Ver archivo `tcc_src/COPYING` para detalles

## Créditos

- **TinyCC**: Fabrice Bellard y colaboradores
- **Adaptación VBA**: Proyecto VbRtcc
