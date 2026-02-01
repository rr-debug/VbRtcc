# TinyCC para VBA Excel 64-bit

Este proyecto permite compilar y ejecutar código C en tiempo de ejecución desde VBA en Excel 64-bit, utilizando el compilador TinyCC (TCC) completo con soporte C99.

## Requisitos

- **Windows 64-bit**
- **Excel 64-bit** (Office 365, Office 2019, etc.)
- **MinGW-w64** (para compilar libtcc.dll) o **TCC precompilado**

## Estructura del Proyecto

```
excel64/
├── bin/                    # DLLs compiladas
├── src/
│   ├── mdTcc.bas          # Módulo principal de TCC para VBA
│   └── mdTccExamples.bas  # Ejemplos de uso
├── build_libtcc_win64.bat # Script de compilación
└── README_ES.md           # Esta documentación
```

## Instalación

### Paso 1: Compilar libtcc.dll

#### Opción A: Usando MinGW-w64

1. Instala MinGW-w64 (64-bit):
   - Descarga de: https://www.mingw-w64.org/
   - O usa MSYS2: https://www.msys2.org/

2. Abre una terminal con MinGW-w64 en el PATH

3. Navega al directorio `excel64`:
   ```cmd
   cd excel64
   ```

4. Ejecuta el script de compilación:
   ```cmd
   build_libtcc_win64.bat gcc
   ```

5. El archivo `libtcc.dll` se creará en `bin/`

#### Opción B: Usando TCC (bootstrap)

Si ya tienes TCC instalado:
```cmd
build_libtcc_win64.bat tcc
```

### Paso 2: Configurar Excel

1. **Copia `libtcc.dll`** de `bin/` a la misma carpeta donde guardarás tu archivo Excel, o a una carpeta en el PATH del sistema.

2. **Abre Excel** y crea un nuevo libro (.xlsm)

3. **Abre el Editor VBA** (Alt+F11)

4. **Importa los módulos**:
   - Archivo → Importar archivo
   - Selecciona `src/mdTcc.bas`
   - Repite para `src/mdTccExamples.bas`

5. **Guarda el libro** como `.xlsm` (Libro de Excel habilitado para macros)

## Uso Básico

### Ejemplo Simple

```vba
Sub MiPrimeraFuncionC()
    Dim ctx As TccContext
    Dim pfnAdd As LongPtr
    Dim result As LongPtr

    ' Código C a compilar
    Dim sCode As String
    sCode = _
        "long long add(long long a, long long b) {" & vbCrLf & _
        "    return a + b;" & vbCrLf & _
        "}"

    ' Compilar y obtener puntero a función
    pfnAdd = TccCompileAndGetSymbol(sCode, "add", ctx)

    If pfnAdd = 0 Then
        MsgBox "Error: " & TccGetLastError()
        Exit Sub
    End If

    ' Llamar la función: add(10, 32)
    result = TccCallFunc2(pfnAdd, 10, 32)

    MsgBox "10 + 32 = " & result

    ' Limpiar
    Call TccDelete(ctx)
End Sub
```

### Uso Avanzado

```vba
Sub UsoAvanzado()
    Dim ctx As TccContext
    Dim pfnProcess As LongPtr

    ' Crear contexto
    ctx = TccNew()

    ' Configurar rutas de includes (opcional)
    Call TccAddIncludePath(ctx, "C:\tcc\include")
    Call TccAddLibraryPath(ctx, "C:\tcc\lib")

    ' Definir macros
    Call TccDefineSymbol(ctx, "DEBUG", "1")

    ' Compilar código
    Dim sCode As String
    sCode = _
        "#ifdef DEBUG" & vbCrLf & _
        "long long process(long long x) { return x * 2; }" & vbCrLf & _
        "#else" & vbCrLf & _
        "long long process(long long x) { return x; }" & vbCrLf & _
        "#endif"

    If Not TccCompileString(ctx, sCode) Then
        MsgBox "Error de compilación"
        Call TccDelete(ctx)
        Exit Sub
    End If

    ' Obtener símbolo
    pfnProcess = TccGetSymbol(ctx, "process")

    ' Usar la función...
    MsgBox TccCallFunc1(pfnProcess, 21)  ' Resultado: 42

    ' Limpiar
    Call TccDelete(ctx)
End Sub
```

## API Reference

### Funciones Principales

| Función | Descripción |
|---------|-------------|
| `TccInitialize(sDllPath)` | Inicializa TCC (carga libtcc.dll) |
| `TccShutdown()` | Libera recursos de TCC |
| `TccNew()` | Crea un nuevo contexto de compilación |
| `TccDelete(ctx)` | Libera un contexto |
| `TccCompileString(ctx, sSource)` | Compila código C |
| `TccRelocate(ctx)` | Reubica el código (necesario antes de obtener símbolos) |
| `TccGetSymbol(ctx, sName)` | Obtiene puntero a una función compilada |
| `TccGetLastError()` | Obtiene el último mensaje de error |

### Funciones de Configuración

| Función | Descripción |
|---------|-------------|
| `TccSetOptions(ctx, sOptions)` | Establece opciones de compilación |
| `TccAddIncludePath(ctx, sPath)` | Añade ruta de includes |
| `TccAddLibraryPath(ctx, sPath)` | Añade ruta de bibliotecas |
| `TccAddLibrary(ctx, sLib)` | Añade una biblioteca |
| `TccDefineSymbol(ctx, sSym, sVal)` | Define una macro |
| `TccSetLibPath(ctx, sPath)` | Establece el directorio base de TCC |

### Funciones Helper para Llamar Código Compilado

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
Compila el código y devuelve el puntero a la función especificada en un solo paso.

## Ejemplos Incluidos

El módulo `mdTccExamples.bas` incluye 10 ejemplos:

1. **Example_AddNumbers** - Suma de dos números
2. **Example_Factorial** - Cálculo de factorial
3. **Example_Fibonacci** - Secuencia de Fibonacci
4. **Example_IsPrime** - Verificación de números primos
5. **Example_ArraySum** - Suma de elementos de array
6. **Example_StringLength** - Longitud de cadena
7. **Example_BubbleSort** - Ordenamiento burbuja
8. **Example_MultipleFunctions** - Múltiples funciones
9. **Example_GCD** - Máximo común divisor
10. **Example_PerformanceTest** - Test de rendimiento

Para ejecutar todos: `RunAllExamples`

## Consideraciones Importantes

### Tipos de Datos

En Excel 64-bit, los punteros son de 64 bits. Usa:
- `LongLng` en VBA para enteros de 64 bits
- `LongPtr` para punteros
- `long long` en C para enteros de 64 bits

### Convención de Llamada

TCC usa la convención **cdecl** por defecto. Las funciones `TccCallFunc*` manejan esto automáticamente.

### Gestión de Memoria

- Siempre llama `TccDelete(ctx)` cuando termines con un contexto
- Llama `TccShutdown()` al cerrar el libro si quieres liberar la DLL

### Limitaciones

- Una vez llamado `TccRelocate()`, no puedes compilar más código en ese contexto
- Para compilar código nuevo, crea un nuevo contexto con `TccNew()`

## Solución de Problemas

### "Failed to load libtcc.dll"

1. Verifica que `libtcc.dll` esté en la misma carpeta que el Excel o en el PATH
2. Verifica que la DLL sea de 64 bits (no 32 bits)
3. Instala Visual C++ Redistributable si es necesario

### "Compilation failed"

1. Verifica la sintaxis del código C
2. Usa `TccGetLastError()` para ver el mensaje de error específico
3. Asegúrate de que los includes necesarios estén disponibles

### Errores de ejecución

1. Verifica que los tipos de datos coincidan (64-bit)
2. Asegúrate de que el puntero de función no sea NULL
3. Verifica los argumentos pasados a la función

## Licencia

- TinyCC está bajo la licencia GNU LGPL
- Este módulo VBA se proporciona bajo la misma licencia
