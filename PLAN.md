# VeryBasic - Plan

VeryBasic is a language based on the VB6 core, with its own compiler, interpreter and debugger. Source files (`.veb`) are compiled to bytecode, which is run by an interpreter (VM). A standalone EXE is the interpreter plus the bytecode. In phase 3 programs can also be compiled to native code.

The debugger is the most important feature. It has to be better than the one in the VB6 IDE, and every design choice below gives way to it when they conflict.

License: MIT.

## 1. Goals

1. Code can be edited while paused, including adding, changing and deleting functions and classes, and the debug session is never lost because of an edit.
2. A crash in the debugged program never takes down the debugger or the IDE.
3. One command line tool, `veb`, does everything: run, debug, build, test.
4. A program builds to a single-file EXE that runs on Windows XP and later. This needs no other tools; only native builds need a C compiler.
5. VeryBasic can eventually compile and run itself.

### Phases

| Phase | Result | Written in |
|---|---|---|
| 1 | Language, VM, debugger, `veb` command line, EXE and DLL output | VB6 |
| 2 | Visual debugger and IDE | VeryBasic, running on the phase 1 VM |
| 3 | Native code through C, x64, self-hosting | VeryBasic, with a little C |
| 4 | Optimizing compiler: native programs without the VM | VeryBasic, with a little C |

### Not in scope

- VBScript compatibility: `Eval`, `Execute`, `GetRef`, `WScript`, `.vbs` files, use as a Windows script engine
- A visual form designer, so far; the designer part of a form is a file that one can read and change
- Editing a document inside of an OLE container
- Stepping backwards in the debugger
- Attaching the debugger to an already running EXE
- Generics, lambdas, class inheritance, `Try/Catch`

## 2. Decisions

| Topic | Decision |
|---|---|
| Compiler and VM | Written in VB6, later compiled by VeryBasic itself |
| Native code | Phase 3: VeryBasic generates C, compiled by TCC, Pelles C, Visual Studio, GCC or Clang. Phase 4: native programs have no VM, no slots and no bytecode |
| Structure | `Core` and command line are separate, sharing source files; no DLL to register |
| Debugged program | Runs in its own process, controlled over a named pipe |
| Source of truth | Plain text; bytecode is regenerated per changed procedure |
| Edit while paused | As in VB6: edit any line, including the current one, and carry on |
| Live objects after an edit | Class instances and UDT values are migrated |
| Phase 1 debugger UI | Console debugger plus a simple VB6 window, which the IDE has replaced |
| IDE user interface | The forms and controls of the standard library; own editor control drawn with GDI |
| IDE and compiler | Two processes, joined by a pipe with lines of text |
| Files | `.veb` only, joined by `Import`; no project file |
| Types | Always known: written with `As` or inferred from an initial value |
| Attributes | VB6 `Attribute` syntax, visible and editable |
| API declares | Unicode by default, ANSI on request; DLL and OBJ files |
| Standard library | Written in VeryBasic, part of `veb.exe`; starts with `Console` and `App` |
| Oldest Windows | XP |
| Bitness | x86; the bytecode does not depend on it, and x64 comes with native code |
| `GoSub`, MDI forms, data binding, DDE | Supported, so that VB6 projects compile without changes |
| Form designer | Not for now |
| Runtime in built programs | The stubs compiled by VB6 are the default, until there is an x64 runtime |
| x64 | Real 64-bit addresses, for EXE and DLL files; `Long` stays 32 bits |

## 3. Structure

| Folder | Content |
|---|---|
| `src/Core` | Lexer, parser, binder, code generator, VM, built-in functions, debug client and debug agent |
| `src/Std` | Standard library, in `.veb` files |
| `src/Cli` | `veb.exe`: commands and console debugger |
| `src/Ide` | IDE with the visual debugger, written in VeryBasic |
| `src/Stub` | EXE and DLL stubs: the VM part of Core, without compiler and debugger |
| `build` | PowerShell scripts, opcode table |
| `test` | Test programs, debugger sessions, expected outputs |
| `doc` | Language, bytecode and debug protocol reference |

When debugging, `veb.exe` starts a second copy of itself as the host of the program:

```
 veb.exe / debugger window / IDE               veb.exe as host
 +--------------------------------+            +---------------------+
 | source text                    |   named    | debug agent         |
 | compiler, symbols, breakpoints | <--pipe--> | VM + bytecode       |
 +--------------------------------+            | user's program      |
                                               +---------------------+
```

The compiler and all symbol information stay on the debugger side. The host receives bytecode and patches, so a future x64 host can be used without changing the debugger.

### Rules for Core source

Core must compile with VB6 now and with VeryBasic later:

- It uses only what both languages support: no file statements, no `GoSub`, no inferred types. Files are read and written through API calls.
- Its `Declare` lines have no `As String` parameters and pass `StrPtr` instead, because the two languages convert strings differently (see 4.6).
- It stays in `.bas` and `.cls` files so that it can be developed in the VB6 IDE. A script converts them to `.veb`.
- From M3 on, the build runs `veb check` over the converted source, so gaps show up early.

## 4. Language

### 4.1 A .veb file

A `.veb` file is an extended `.bas` module. It is UTF-8 with BOM, or in the system code page without one.

```vb
Attribute VB_Name = "mdMain"
Attribute App.Title = "Stock watch"
Attribute App.Version = "1.0.0"

Import "lib\mdFormat.veb"
Import "lib\mdTools.veb" As Tools
Import Library "Microsoft ActiveX Data Objects 2.8 Library"

Private WithEvents m_oFeed As cFeed

Class cFeed
    Event PriceChanged(ByVal Symbol As String, ByVal Price As Currency)

    Property Get Name() As String
    Attribute Name.VB_UserMemId = 0
        Name = "Feed"
    End Property

    Sub SetPrice(ByVal Symbol As String, ByVal Price As Currency)
        RaiseEvent PriceChanged(Symbol, Price)
    End Sub
End Class

Sub Main()
    Dim nCount = 5
    Dim sTitle As String = Tools.GetTitle()

    Set m_oFeed = New cFeed
    m_oFeed.SetPrice "ABC", 12.5
    Console.WriteLine sTitle & " " & nCount
End Sub

Private Sub m_oFeed_PriceChanged(ByVal Symbol As String, ByVal Price As Currency)
    Console.WriteLine Symbol & ": " & Price
End Sub
```

What is new compared to a `.bas` file:

| Feature | Rule |
|---|---|
| `Class ... End Class` | Any number per file, `Public` or `Private`, with everything a `.cls` can do |
| `WithEvents` in a module | Allowed; handlers are named `Variable_Event` as in a class |
| Arrays `WithEvents` | `WithEvents cmdItem() As cButton`, for classes of the program. As for control arrays in VB6, the handler gets `Index As Integer` first, and the array has `Count`, `LBound`, `UBound` and `Item` |
| `Partial Class` | More members of a class that is in the same file or in one that imports this file. All parts see the private members, while `Option`s and private names outside the class stay with their file. `Partial` is written only on the additional parts |
| `Import` | See 4.2 |
| Initial values | `Dim x As Long = 5`, assigned each time the line is reached |
| Values of arrays | `Dim aSizes() As Long = Array(16, 32)` and `Private Const MyData() As Byte = Array(1, 2, &HFF)`. `Array` takes the type of the variable, constant or parameter that it goes to, with values checked by the compiler. The elements of a constant cannot be changed. Among bytes a hexadecimal number with more than two digits is a row of bytes in the order of its digits, of any length: `Array(&H1234567890ABCDEF, _`. With a type character, `&H1234&`, it stays one number |
| Inferred types | See 4.3 |
| Code outside procedures | See 4.4 |

### 4.2 Import

- `Import "file.veb"` makes the file's `Public` names visible in the whole program, like a module in a VB6 project. If two files share a name, write `mdFormat.Name`. A name of the program comes before the same name in the standard library.
- `Import "file.veb" As Tools` makes them visible only through the prefix, and only in the importing file.
- Paths are relative to the importing file. A file is loaded once, however many times it is imported, and two files may import each other.
- `Import Project "shop\shop.veb"` takes a file and those that it imports as a project of its own, with the rules of a referenced project in VB6:
  - Its files see each other. Outside only its public classes, enums and UDTs are seen, not procedures, variables or constants of its files.
  - It sees nothing of the program. A name of the own project comes first, then those of other projects in the order of their imports, then the library.
  - The name of its first file goes in front of its types where others have the same name, `Shop.cItem`. With `As Prefix` the prefix is always needed.
  - `Main` in its first file runs before the program starts, that of a project it uses before its own. VB6 calls it with the first object.
  - The public members of a class with `Attribute VB_GlobalNameSpace = True` are used without an object, `GlobalMultiUse` in VB6. Each project gets its own object. The built-in functions come before them.
  - Each project has its own type libraries, in the order in which it imports them.
  - `CreateObject("Shop.cItem")` makes an object of a public class of the project, and nothing has to be registered. API functions such as `CLSIDFromProgID` know only what is registered.
  - A file belongs to the project that imports it first. `App` is that of the program.
  - The program has the resources of all its projects, those of the files in their `Attribute App.ResFile`. When two have the same type and number, that of the program or of the project that was imported first is used, and `veb check` gives a warning. Pictures of icons and cursors get other numbers by themselves.
- `Import Library` references a COM type library by name, path or GUID. A version can follow the GUID, as in `"{F5078F18-C551-11D3-89B9-0000F81FE221}#3.0"`, otherwise it is the newest one. Some libraries have an object whose members need no name in front: `OpenDatabase` of DAO is `DBEngine.OpenDatabase`, and the object is made when it is used for the first time. With `As Prefix` its names need the prefix. The compiler checks members, arguments and constants. Calls go through `IDispatch`, or for an interface without it, such as `IFont`, through its own table of methods: a failed `HRESULT` becomes an error and the last `[out, retval]` parameter is the result. `IUnknown` holds any object. UDTs of the library can be used as any others, but a method with a UDT passed by value is not supported.
- Functions in the `module` sections of a type library are called as if they were declared with `Declare`, also with the name of the library or the module before them. They are read as VB6 does it: an `LPSTR` gets an ANSI text, an `HRESULT` becomes an error and the `[out, retval]` parameter is the result. As in VB6, a library with an ActiveX control has also the name with `Ctl` at the end, `MSComctlLibCtl` for `MSComctlLib`.
- `New` makes an object of a `coclass`. `Import Library "ComTypes"` needs no file: this library is inside `veb.exe` and has interfaces, classes and structures of Windows for which there is no other type library, such as `FileOpenDialog`, `IShellItem`, `IDataObject` and `ITypeInfo`. The compiler and the IDE use it too. Its source is `src/Core/ComTypes.odl`. The modules of the VM still call interfaces by their place in the table, because an object there is an address in the memory of the program and the runtime is compiled without a VM.
- `Implements` accepts classes of the program and interfaces of type libraries, dual ones and those without `IDispatch`. An object of the class is then a normal COM object with that interface for outside code. Two things go further than VB6: methods that do not return an `HRESULT`, and interfaces that extend another one. A method with an `LPSTR` or `LPWSTR` parameter is not supported.
- Libraries of other programs can have what Visual Basic cannot declare: fields that are closer together, functions of a module that are properties (`MemLong(Address) = 5`), ANSI and Unicode texts in the same function, parameters that are only `void`, `[vararg]` methods, also in `Implements`, and methods that return a UDT, which a class cannot implement.
- Interfaces without `IDispatch` come only from type libraries. Describing one in the source is left for later, and then with the syntax of twinBASIC.
- Paths starting with `std\` refer to the standard library inside `veb.exe`.

### 4.3 Types

- **Always declared.** `Option Explicit` is always on. A missing `As` is an error for variables, parameters, return values and fields, unless a variable has an initial value. Module variables get their types in the order in which they get their values, so one can only use those before it.
- **Variant is a choice.** `Variant` and `Object` work as in VB6 but have to be written out. An initial value of type `Variant` does not infer a type.
- **Literals are as in VB6.** `Dim n = 5` is an `Integer`, `Dim l = 5&` is a `Long`, and `32767 + 1` overflows.
- **Available types:** `Boolean`, `Byte`, `Integer`, `Long`, `LongLong`, `LongPtr`, `Single`, `Double`, `Currency`, `Date`, `String`, `String * N`, `Object`, `Variant`, enums, UDTs, classes, arrays with any lower bound.
- `DefObj A-Z` and similar are accepted, so that existing modules load.

### 4.4 Where a program starts

At `Main`, a `Sub` or a `Function ... As Long` that returns the exit code. A file without `Main` runs its code outside procedures from top to bottom. Having both is an error, and imported files cannot contain such code.

Variables declared outside procedures are module variables. The code itself is compiled as a hidden procedure, so it can be debugged and edited like any other.

### 4.5 The VB6 core

- Error handling with `On Error GoTo`, `On Error Resume Next`, `Resume`, `Err`, `Erl`
- `Optional`, `ParamArray`, `Property` procedures, `Friend`, `Static`, `Implements`, events
- `Declare` (see 4.6), `AddressOf`, `VarPtr`, `StrPtr`, `ObjPtr`
- `#If`, `Option Base`, `Option Compare`, labels and line numbers
- COM objects, early bound through type libraries or late bound
- `GoSub`, `On x GoTo` and `On x GoSub` with lists of labels
- UDTs in a `Variant`, also in a `Collection`. Their fields are found by name, `vItem.Text = "a"`, and a `Variant` with another type is error 13. An array of UDTs cannot be in a `Variant`
- `Tab` and `Spc` in all kinds of `Print`, and `Width #`
- `Line (1, 2)-(3, 4), vbRed, BF`, `PSet (1, 2)`, `Circle (1, 2), 5` and `Print a; b` of a form, which are calls of methods with these names in any class
- The VB6 function library: strings, math, dates, `Format`, `Collection`, `MsgBox`, `Command$` and so on

Strings, arrays, variants and UDTs have the same memory layout as in VB6, so existing pointer techniques keep working.

The reference for all results is VB6 P-code, which is also what the VB6 IDE runs. Native code of VB6 differs in a few cases, such as `Byte` multiplication without an overflow check. As in VB6, `CStr` follows the regional settings. The known differences are:

- `True \ "12"` and `True Mod "12"` convert the string to a number, not to `Boolean`.
- A date that gets out of range is error 6 (Overflow), not 5.
- The last digit of a division by `Currency` can differ, because VB6 keeps more precision.
- `x Mod -1` is 0 also for the lowest `Long` and `Integer`, where VB6 reports error 6, and `Sin`, `Cos` and `Tan` take numbers of any size.
- `Mid$(sText, 2) = sText` uses the text as it was before the statement, where VB6 copies what it has just written.
- `a&b` without spaces joins strings, where VB6 reports an error.

**Variants.** A value that has a type decides how it is compared with a `Variant`: `vText = 10` compares numbers and `vNumber = "10"` texts, while two Variants with a text and a number are never equal. `Single` is compared with `Double` and `Currency` as `Single`. Functions such as `Trim`, `Left`, `Len` or `Year` give `Null` when their argument is a `Variant` with `Null`. `Trim$` and an assignment to a variable with a type are error 94. An initial value of such a function still gives its variable a type: `Dim sText = Trim(vText)` is a `String`.

**Return.** `Return lSize` in a function or a `Property Get` sets the result and leaves the procedure, as in C. An object needs no `Set`, also when the result is a `Variant`. `GetSize = lSize` with `Exit Function` works as before. A function needs a value after `Return`, a `Sub` cannot have one. `[Return]` is a name of the program.

**GoSub.** In a procedure with `GoSub` a `Return` without a value goes back to the statement after it. Each call has its own places to return to, in a hidden local variable, so it works with recursion, error handlers and edits while paused. Without `GoSub` a `Return` alone leaves the procedure, where VB6 reports error 3; `veb import` writes `Error 3` for it.

**Errors that VB6 finds only when it runs.** A few statements compile in VB6 and always fail, such as `Text1.Clear`, `oPicture = Nothing` or a `Long` variable for a parameter `ByRef nValue As Integer` of a user control. They compile here too, with the warning 2011, and give the same error.

**Names.** A bare word belongs to the language, the same word in brackets is a name of the program:

- `[...]` can hold any characters except `]` and a line end, for example `[First Name]`, `[_x]` or `[Next]`. `[MyVar]` is the same name as `MyVar`. A type character can follow, as in `[First Name]$`.
- `Stop`, `Open`, `Close`, `Get` and other words of statements are not reserved, so `sTop` can be a variable. `Stop` alone is always the statement, a procedure with that name is called with `[Stop]` or `Me.Stop`, and `veb check` warns where both are possible. `Stop:` is a label.
- Methods, properties and events of a class can have reserved words as names without brackets: `Public Sub Next()`, then `oItem.Next`. Inside the class it is `Me.Next`, and the result is set with `[Next] = 5`.
- The file statements follow the same rule: `Close 1` is the statement and `[Close] 1` calls a procedure.

### 4.6 API declares

```vb
#If Win64 Then
    Private Const LIB_HASH As String = "lib\hash64.obj"
#Else
    Private Const LIB_HASH As String = "lib\hash32.obj"
#End If

Private Declare Function MessageBox Lib "user32" Alias "MessageBoxW" (ByVal hWnd As LongPtr, ByVal Text As String, ByVal Caption As String, ByVal Flags As Long) As Long
Private Declare Ansi Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal ProcName As String) As LongPtr
Private Declare Function CalcHash Lib LIB_HASH (Data As Byte, ByVal Size As Long) As Long
```

**Strings are Unicode by default.** `As String` passes the string as it is, including strings inside UDTs. This differs from VB6, which converts to ANSI and back. There are two ways to get the VB6 behavior:

- `Declare Ansi` for one function
- `Option Declare Ansi` at the top of a file, for modules brought over from VB6

`veb check` warns about a Unicode declare with string parameters whose real name ends in `A`, such as `MessageBoxA`. That is what a forgotten conversion looks like.

**`Lib` accepts a constant** as well as a literal. It can be any `String` constant known at compile time, including one from an imported file.

**A UDT at an address.** Where a parameter is a UDT, `ByVal` before a number passes it as the address, both to a `Declare` and to procedures and methods of the program:

```vb
ShowFirst ByVal VarPtr(uSecond)
hEvent = CreateEvent(ByVal 0, 1, 0, 0)
```

The procedure reads and writes that memory with its own type, so nothing is copied or converted. As with `CopyMemory`, the address is not checked, and a wrong one can end the program. Without `ByVal` a UDT of another type is still a compile error. The debugger shows `<invalid address>` for what it cannot read.

**`Lib` accepts an OBJ file**, recognized by its `.obj` extension, with a path relative to the source file. A small linker, part of Core, turns it into normal executable code (see section 5):

- `veb build` links it into the EXE or DLL, so the output stays a single file. `veb run` and `veb debug` link it into a temporary DLL and load that.
- Whether a function is `stdcall` or `cdecl` is read from its decorated name in the OBJ: `_add` is `cdecl`, `_add@8` is `stdcall`. `CDecl` can still be written, and is an error if the name says otherwise.
- Functions the OBJ itself needs are looked up in the program's other OBJ files, then among its DLL declares, then in `msvcrt.dll`. A name that cannot be found is a compile error.
- Plain C and assembly code are supported. C++ exceptions, thread-local variables and link-time code generation (`/GL`) are not, and are reported as errors.

**`CDecl` functions and callbacks.** The word follows the name, both in a `Declare` and in a procedure that outside code calls through `AddressOf`:

```vb
Private Declare PtrSafe Function add CDecl Lib MATHLIB (ByVal a As Long, ByVal b As Long) As Long
Private Declare Sub qsort CDecl Lib "msvcrt" (Base As Any, ByVal Count As Long, ByVal Size As Long, ByVal Compare As LongPtr)

Private Function CompareLongs CDecl(Left As Long, Right As Long) As Long
    CompareLongs = Sgn(CDbl(Left) - Right)
End Function

qsort aData(0), 1000, 4, AddressOf CompareLongs
```

- Without `CDecl` both are `stdcall`, as in VB6. x64 has only one convention, so there `CDecl` is accepted and has no effect.
- `PtrSafe` is accepted and has no effect, so VBA declares can be used unchanged. `PtrSafe`, `Ansi`, `CDecl`, `Lib` and `Alias` are ordinary names everywhere else.
- `CDecl` is allowed on any `Sub` or `Function` in a module, and on `Private` and `Friend` ones in a class. `Public` methods can be called by other programs, for which COM requires `stdcall`. Calls from VeryBasic code are not affected by it.
- A `CDecl` declare can end in `ParamArray Args() As Variant` for C functions such as `printf`. Values are passed as C expects them: `Byte`, `Integer` and `Boolean` as `Long`, `Single` as `Double`, strings as a pointer to their text.
- A `cdecl` function declared without `CDecl` gives error 49 (Bad DLL calling convention). The opposite mistake does no harm.
- Outside code that gets a callback with the wrong convention usually crashes, and this cannot be caught at run time. `veb check` therefore warns when `AddressOf` is passed directly to a declare with the other convention.
- If a DLL does not have the function but has a decorated one, such as `_add@8`, the error message names it.

**`AddressOf` is an expression of type `LongPtr`.** VB6 allows it only as an argument, so its programs need a function that returns the argument. Here `uClass.lpfnWndProc = AddressOf WndProc` works too.

**Methods as callbacks.** `AddressOf Me.WndProc`, `AddressOf WndProc` inside the class and `AddressOf oItem.WndProc` give the address of a method for this one object, so a window procedure or a timer needs no table of objects:

- The same object and method always have the same address, also in `Class_Terminate`, where the callback is usually removed.
- The address does not keep the object. After its end calls of the address return 0. It is given to another object as late as possible, but such calls are still a mistake of the program.
- The variable has to be of a class of the program. `Private` methods have addresses only inside their class.
- A built file has a fixed number of these addresses, 1024 for all objects that exist at the same time, because it never creates code. `Attribute App.MaxMethodAddresses = 5000` changes it, up to 65536. When there are no more, `AddressOf` gives error 7. A program without `AddressOf` for methods has none of them. `veb run` and the debugger have no limit.

Parameters and results of callbacks:

| Type | Rule |
|---|---|
| `Byte`, `Boolean`, `Integer` | Only the bytes of the type are read; C leaves the rest undefined |
| `ByRef` | The address that was passed, used directly. If it is 0, the parameter is an empty variable that nobody else sees |
| `String` | A COM string, as in VB6. `veb check` warns when `AddressOf` is used on such a procedure; C text is received as `ByVal ... As LongPtr` |
| Result `Single`, `Double`, `Date` | Returned as C returns floating-point numbers |
| Result `Currency` | Returned as a 64-bit integer; this is also how a `Declare` receives one |
| UDT by value, UDT as a result | Not supported, as in VB6 |

### 4.7 Attributes

`Attribute` lines are part of the visible source. Supported are those of VB6, such as `VB_Name`, `VB_Description`, `VB_UserMemId`, `VB_PredeclaredId`, `VB_Exposed` and `VB_Creatable`. Unknown attributes give a warning in `veb check`.

`Attribute VB_Base = "Form"` in a class names a variable of the class that holds an object of the program. The members of that object can then be used like those of the class: `Caption` alone means `Form.Caption`, `oEdit.Caption` works from outside, and the object can be passed where the type of the variable is expected. `Nothing` stays `Nothing` there, and `Is` sees one object. Names of the class itself come first. The events of the object are also those of the class, and late calls find its members too. This is how a form gets the members that every form has, without inheritance. `Attribute VB_Base = "Object"` makes the class another name for `Object`, as `Control` is in VB6.

A second `Attribute VB_Base` can name a variable with an object from a type library, or `As Object`. Its members come after those of the class and of the object in the first one, and before those that this object takes from its own base. Its events are those of the class too, and outside code that asks for an interface of it gets one. Two other attributes are for the standard library: `VB_InterfaceId` is the interface of COM that a class stands for, so a class of the program that implements this interface from a type library can take its place, and `VB_Customizable = True` lets a program use members that the class does not have, which is an error only at run time. A class whose `VB_Base` is the name of another class of the same file is only another name for it, as `VBControlExtender` is for `ControlBase`.

`Attribute App.*` in the starting file sets what a project file would: title, version, icon, resource file, EXE or DLL, console or windowed. An EXE without `Attribute App.Icon` has the icon of `veb.exe`, unless its resource file has another one. `Attribute App.Type = "DLL"` makes a DLL, which needs no `Main` and cannot use `End`.

`Attribute App.ThreadingModel = "Single"` puts all objects of a native DLL on the first thread of the process, with one copy of the module variables. Without it the DLL is `Apartment`: each thread has its own objects and module variables, as in VB6. A DLL with bytecode is always `Single`. See phase 4 in section 9.

A native EXE can run its procedures on threads that it starts itself. It is `Apartment` when it calls `CreateThread` and has a procedure for `AddressOf`, or when `Attribute App.ThreadingModel` says so, and `"Single"` switches this off. See "Threads of an EXE" in section 9.

`Attribute App.LargeAddressAware = True` lets a program of 32 bits use 4 GB of memory on Windows of 64 bits instead of 2, as `/LARGEADDRESSAWARE` does in VB6. Addresses above 2 GB are negative numbers, so a program that compares or adds addresses has to be ready for them. `veb.exe` and the IDE have it.

`Attribute App.ResFile = "shop.res"` names a 32-bit resource file for `LoadResString`, `LoadResData` and `LoadResPicture`. `veb run` and the debugger read the file itself, and `veb build` copies its resources into the EXE or DLL, where the API functions of Windows find them too. The version in it is ignored, `App.Version` is used. Icon 1 is the one of the program, so it cannot be in the file together with `App.Icon`.

`Attribute App.Manifest = "shop.manifest"` puts the text of this file as the manifest in the EXE or DLL, for example for the new common controls of Windows, reg-free COM or high-resolution screens. `veb build` stops when the file is not a manifest, because Windows would not start such a program. It cannot be together with a manifest in the resource file. With `veb run` and in the debugger the manifest is not used.

`veb res shop-res.veb` makes such a file, `shop-res.res`, from a source file that has only `Attribute Res.*` lines. VB6 projects can use it too:

```vb
Attribute Res.Icon(1) = "shop.ico"
Attribute Res.Cursor("HAND") = "hand.cur"
Attribute Res.Bitmap(101) = "logo.bmp"
Attribute Res.String(1) = "First line" & vbCrLf & "Second line"
Attribute Res.CompressedData("PRICES") = "prices.csv"
Attribute Res.Data("README", "CUSTOM") = "readme.txt"
Attribute Res.Language = 1026
Attribute Res.String(1) = "..."
```

- The arguments are those of the function that reads the resource, so `Res.Data(Id, Format)` belongs to `LoadResData(Id, Format)`. Without a format it is 10, `RCDATA`. An argument is a number or a name.
- `Res.CompressedData` has the same arguments. The data is a cabinet file (MSZIP) with a mark in its header, and `LoadResData` returns what it was made from. Without the mark data is returned as it is, so a `.cab` file in `Res.Data` stays one. `LoadResData` of VB6 returns the cabinet file.
- Paths are relative to the source file. The files are read when `veb res` runs, not when the program is built. A `.res` file with the same resources is not written again.
- `Res.Language` is for the lines after it. It starts with 1033, English.
- `#If` works in it. Values can be joined with `&` and use the constants of the language.

The texts of the standard library are in `veb.exe` in this way, see `src/Core/library.veb`.

### 4.8 Forms

A form is a class in two files. `fMain.veb` has the code, as the visible part of a `.frm` in VB6. `fMain.designer.veb` has the controls and their properties as a `Partial Class` that a designer can rewrite:

```vb
Partial Class fMain
    Private WithEvents Form             As Form
    Attribute VB_Base = "Form"
    Public WithEvents cmdOK             As CommandButton

    Private Sub Class_Initialize()
        Set Form = New Form
        Form.Attach Me
    End Sub

    Private Sub Class_Terminate()
        Form.Detach
    End Sub

    Private Sub Form_CreateControls()
        With Form
            .Caption = "Order"
            .ClientWidth = 6000
            .ClientHeight = 4500
        End With
        Set cmdOK = Form.AddControl(New CommandButton, "cmdOK")
        With cmdOK
            .Caption = "&OK"
            .Move 120, 3840, 1215, 375
        End With
    End Sub
End Class
```

- An array of controls is a `WithEvents` array, `Public WithEvents txtName() As TextBox`, and its handlers get `Index` as in VB6. `Count` and `For Each` pass over places without a control. Where an object is needed, as in `Sub Init(oItems As Object)`, the array becomes a `ControlArray` with `Count`, `LBound`, `UBound`, `Item` and `For Each`.
- `AddControl` after the form is loaded shows the control at once, while `Controls.Add` leaves it hidden, as in VB6.
- Pictures are constants, `Private Const Form_Icon() As Byte = Array(&H424D..., _`, used as `MakePicture(Form_Icon)`.
- A user control is made in the same way with `UserControl` in the place of `Form`. `StoreProperty` keeps a value from the designer until `ReadProperties` asks for it.
- Without a project file the program shows its first form itself: `fMain.Show`, then `RunForms`, which returns when all forms are unloaded.
- `UserControl.Width` and `Height` are in twips and are seen only by the control itself. A form uses those of the control in its own scale, as with `Extender` in VB6. They are `Friend` members, which an object named in `VB_Base` shows only to the class that has it and to its own file.
- `Set imgLogo = LoadPicture(...)` is for the default property of the control, a variable of its type cannot have a picture.
- An MDI form is a class with `Attribute VB_Base` for an `MDIForm`. A child gets its frame in the event `GetMDIForm(Frame As Object)`, which `veb import` writes. `Arrange`, `ActiveForm`, `AutoShowChildren`, the list of windows in a menu and merged menus work as in VB6.
- `DataSource`, `DataField`, `DataMember` and `DataFormat` bind controls to a `Recordset`, a `DataEnvironment`, a class with `DataSourceBehavior` or the control `Data`, which needs the DAO of Access on the computer.
- `LinkTopic`, `LinkItem`, `LinkMode` and the events `Link...` are DDE through DDEML. The service has the name in `App.Title`.
- Property pages and user documents are imported with their code, without a container that shows them.
- A user control can have windows from `CreateWindowEx` inside. The focus there is the focus of the control, and Tab, the arrows, Enter and Escape go through the form, as in VB6. An object for `SetActiveObject` of the frame sees the keys first, so the controls of VBCCR work without changes. The form asks the `IOleControl` of a user control for the keys that it keeps, Enter and Escape, and for its letters with Alt, also when the program has replaced the table of this interface. An interface of the control is one of the whole control, as in COM.
- Differences from VB6: the controls exist before `Form_Initialize`, and `GotFocus` and `LostFocus` come at once and not with the next message, so `Click` comes after them. Between MDI children `LostFocus` comes in another order, and the menu changes later. `Validate` of `Data` does not come for a move by code. A program can have a DDE conversation with itself.

### 4.9 Standard library

The standard library is a set of `.veb` files inside `veb.exe`. It can be stepped into and read like any other code, and built files contain only the parts that are used.

| Part | Where | Why |
|---|---|---|
| `Err`, `Erl`, `Debug` | Language | Tied to error handling and to the debugger |
| `Left$`, `Format`, `Collection`, `MsgBox` and so on | Language | Run natively for speed; same as in VB6 |
| `Console`, `App` | Library, always available | Ordinary code over API calls |
| Forms and controls | Library, through `Import "std\Forms.veb"` | A program without windows does not carry them |
| Regular expressions, dictionary, files | Library, later, through `Import "std\..."` | Not needed by every program |

- `Console` has `Write`, `WriteLine`, `ReadLine` and `WriteError`. It handles Unicode and redirected input and output.
- `App` has `Path`, `EXEName`, `Title`, the version numbers and `hInstance`.
- `Console` and `App` are imported automatically with their name as prefix, as if by `Import ... As Console`. Their functions never clash with the program's own names.
- `std\Forms.veb` has `Form`, `UserControl`, the controls that VB6 has without an OCX, `Screen`, `Clipboard`, `Printer` and `PropertyBag`. They are classes over API windows, with the properties and events of VB6 and in the same order.
- `Forms` keeps the number of a control in the window property `VeryBasicSlot`. `GWL_USERDATA` of its windows is free for the program, as in VB6.
- `std\ComctlLib.veb` has `ImageCombo`, `ImageList`, `ListView`, `ProgressBar`, `Slider`, `StatusBar`, `TabStrip`, `Toolbar` and `TreeView` for programs that use `comctl32.ocx` or `mscomctl.ocx`. They are made in the same way and do not need the OCX.
- `std\MSComDlg.veb` has `CommonDialog` with the dialogs of Windows and the constants `cdl...`. `ShowPrinter` with `PrinterDefault` changes the object `Printer` and never the default printer of Windows. `Action` can only be written.
- `std\RichTextLib.veb` has `RichTextBox`, the class `RICHEDIT` of `riched32.dll`. It counts the end of a line as two characters, as the control of VB6 does, which a newer one would not. `OLEObjects` adds files and pictures to the text.
- `std\OleContainer.veb` has `OLE`, the container `VB.OLE`: `CreateEmbed`, `CreateLink`, `DoVerb`, `DataText`, `Object`, the clipboard and files. The document opens in a window of its own program. Files of `SaveToFile` have another format than in VB6, and `Picture` is missing.
- `std\ActiveX.veb` puts controls from other ActiveX files on forms. `ActiveXHost` has what a form gives to each control and the interfaces of COM that a control expects: a place with a window, ambient properties, a property bag with the values from the designer, the extended control and `IVBGetControl`, by which controls that VB6 has compiled find those that are on them. A class for a control names an `ActiveXHost` and the object of the control in its two attributes `VB_Base`. `Controls.Add` makes one at run time, whose events all come as `ObjectEvent`. Controls of VB6 also call the methods of forms and user controls by their places in the table, so in a program with such controls each object has a table of that size, whose methods return an error. A program for x64 needs a control for x64.
- `Validate` comes when the user moves the focus with a key or the mouse, not when the code does it. The control that gets it is the last one with the focus that has `CausesValidation`, and with `Cancel` the focus goes back to it. A key that leaves a user control also asks the control inside. A command button has no such event.
- `GotFocus` and `LostFocus` of a user control on a form are for the control with everything in it, `UserControl_GotFocus` is only for its own window.
- `ToolTipText` and `CausesValidation` work for all controls. `Visible` of a control with a window is `False` as long as its form or its container is hidden, so in `Form_Load` only the style `WS_VISIBLE` of the window tells what the designer has set, as in VB6.
- `std\MSComCtl2.veb` has the controls of `comct232.ocx` and `mscomct2.ocx`: `DTPicker`, `MonthView`, `UpDown`, `Animation` and `FlatScrollBar`, over the classes of `comctl32.dll`. The buddy of an `UpDown` is set after all controls of the form are made.
- When debugging, single steps pass over the library. A breakpoint in a library file stops there, and from then on it can be stepped through.
- An error inside the library belongs to the statement of the program that called it.
- `Debug.Print` writes to the debugger and is removed from built files.

## 5. Bytecode and VM

These rules exist so that live editing, native code and x64 stay possible. They are expensive to add later.

1. **Stack machine, one statement at a time.** The evaluation stack is empty between statements, and nothing is optimized across statements.
2. **Position is (statement, offset in statement).** An unchanged statement always compiles to the same code, so a paused position survives edits around it.
3. **Stable variable slots.** An edit never renumbers existing locals. New ones go at the end, deleted ones leave a hole.
4. **Calls go through a procedure table.** Replacing a procedure means replacing one table entry.
5. **Frames belong to the VM.** A VeryBasic call does not use the native stack, so any frame can be inspected and changed.
6. **One path for all writes.** Every store to a variable, field or array element goes through the same few routines. Data breakpoints hook in there.
7. **Typed instructions and a typed stack.** `Long` arithmetic never passes through a `Variant`, and the type of every stack entry is known when compiling. Native code generation depends on this.
8. **No sizes or offsets in the bytecode.** UDT fields are referenced by index, and the loader computes offsets for the current bitness.
9. **Program errors are values, not VB6 errors.** Operations that can fail return a result code. The VM never needs `On Error` to run a program, which also keeps it usable in the VB6 IDE with "Break on All Errors".
10. **Error handling is explicit.** `On Error` only sets a value in the frame that names the active handler. Tables list where each handler starts and where `Resume` can continue, so native code can use the same information.
11. **The interpreter loop stays thin.** Anything beyond moving values and simple arithmetic is a separate function outside the loop, which native code can call too.
12. **No debug cost in built files.** The stubs are compiled without the debug hooks, using `#If`.
13. **Frames move to new code one at a time.** A running call keeps the version of the procedure it started with. After an edit it moves to the new version when it is on top of the stack and reaches its next statement, so nothing on the stack below it has to be corrected.

The opcode table is a single text file. A PowerShell script generates the VB6 module and the reference from it. The bytecode carries a format version, which the loader checks.

API and COM calls go through `DispCallFunc`, which handles both `stdcall` and `cdecl`. Calls from outside into a program (`AddressOf`, `Implements`, events, DLL classes) go through small machine code stubs. These and the linker sit together, since they are the only parts tied to x86.

### Callbacks on x86

Each procedure used with `AddressOf` gets one stub of about 60 bytes. It keeps its address for the whole run, so code such as `UnhookWindowsHookEx` or `RemoveWindowSubclass` always finds what was registered.

1. The stub compares the current thread with the one the program runs on.
2. It calls one fixed VB6 function with the number of the procedure, the address of the arguments and a place for the result.
3. That function copies the arguments to the VM stack, by the types of the parameters, and runs the procedure until it returns.
4. The stub loads the result into `EDX:EAX`, or into the floating-point register for `Single`, `Double` and `Date`.
5. It returns. This is the only difference between the conventions: a `stdcall` stub removes the arguments from the stack, a `cdecl` stub leaves them.

Rules for the VM:

- **Nested runs.** The VM can be entered again while an API call is in progress. The new frames go on the same VM stack above a marker, so the call stack shows the callback, the API call and its caller together.
- **Errors stay inside.** An error cannot pass through C code. If the callback does not handle it, the program ends with the error message, as in VB6. `On Error` in the procedure that made the API call does not see it. The debugger still stops at the failing line first.
- **`End` in a callback** ends the process at once, because the C code in between cannot be unwound.
- **Other threads.** The VM runs on one thread, the one that the program was started on. On any other the stub returns 0 without entering the VM and counts the call. The program gets an error after its current API call returns, instead of crashing as in VB6. `CreateThread` with a procedure of the program gives the error at once, because a program that waits for its thread would never return from the wait. A native program without threads of its own does the same, one with them is described in "Threads of an EXE" in section 9.
- **Memory.** `veb run` and `veb debug` create stubs in memory that is never writable and executable at the same time. In built files the linker writes them, and they reach the VB6 function and the thread number through two variables that are set at the start.

A trial from VB6, both P-code and native, confirmed this design. `qsort` from `msvcrt` sorted 1000 numbers through a `cdecl` stub, and a call from another thread was refused. `DispCallFunc` reported a `cdecl` function called as `stdcall`, and called a `stdcall` function correctly as `cdecl`. A callback with the wrong convention crashed the process.

### The linker

It does only what is needed to join OBJ files with a ready-made stub, not what a general linker does.

1. Reads the sections, symbols and relocations of the OBJ files and drops unused and duplicate sections.
2. Finds every external name, or reports it as an error (see 4.6).
3. Appends the code and data to the stub as ordinary sections, with code marked as executable but not writable.
4. Extends the import table with the DLL functions the OBJ files use, and for DLL output the export and relocation tables.

VB6 output suits this. The EXE files examined have a fixed load address and no relocation table, and both EXE and DLL files have room for more section headers.

**Built files never create code at run time.** The machine code stubs for `AddressOf`, `Implements`, events and DLL classes are known when building, so the linker writes them as normal code too. For methods it writes a fixed number of them, and which object and method each one calls is data. Code created in memory is one of the things antivirus programs look for. A program that brings its own machine code still makes it itself. Only `veb run` and `veb debug` create stubs at run time, because live editing needs new ones.

## 6. Debugger

### 6.1 Compared to the VB6 IDE

| | VB6 IDE | VeryBasic |
|---|---|---|
| Program crashes | IDE goes down with it | Only the host process ends; the last known state stays visible |
| Edits that force a reset | Several kinds | None |
| Breakpoints | Line only | Condition, hit count, log a message without stopping |
| Variable changes unexpectedly | Watch, slow | Data breakpoint showing old value, new value and line |
| Error under `On Error Resume Next` | All-or-nothing setting | Stop at the failing line, filtered by error number |

A data breakpoint compares the memory of the variable before every statement, so the program runs slower while one is set. It follows the path to the variable when an object in it is replaced, stays through edits, and ends when the variable is gone. When a field is watched and its object is freed, this may go unnoticed.

Also included: step into/over/out, run to cursor, Set Next Statement, call stack, locals, watches, changing values, and an Immediate window that can call the program's own functions. Breakpoints in functions called this way are ignored.

### 6.2 Editing while paused

When the cursor leaves an edited line, the procedure is recompiled and sent as a patch. All parts of a patch are applied together or not at all.

| Edit | Result |
|---|---|
| Current line changed | The new version of the line runs next |
| Current line deleted | Execution continues from the next remaining line, or after `End If` when that line is in another branch |
| Lines added or deleted elsewhere | Position and variables are kept |
| Line that is waiting for a call to return | The call finishes with the old line, then the new code takes over. Until then the waiting procedure shows its old variables |
| Line moved into a new `For` or `With` | Error 92 or 91 if the block was never entered |
| Local variable added, deleted, retyped | Added: empty. Deleted: dropped. Retyped: converted. A `ByRef` parameter with a new type becomes a copy, so later changes do not reach the caller |
| Current line moved | The debugger follows it when two lines change places. When it moves further, execution stays at the place |
| Function added | Can be called at once, also from the Immediate window |
| Function deleted | Running calls finish; lines still calling it are marked as errors. If it is put back, running calls continue in it |
| Function parameters changed | Every caller is recompiled; those that no longer fit are marked as errors |
| Procedure used as a callback changed | Outside code keeps the same address and reaches the new version |
| Its parameters, result or `CDecl` changed, or it is deleted | The next `AddressOf` gives a new address. Outside code that still calls the old one runs the old version, because its arguments fit only that one |
| `Import` added | The file is loaded and its names can be used at once |
| `Declare` or its `Lib` constant changed | The next call uses the new library or function |
| Syntax error | The line turns red and the session stays. Execution stops when it reaches the broken procedure, which can be fixed there |

### 6.3 Classes and UDTs while paused

**Classes** accept any change. Fields with the same name keep their value, new fields are empty, and retyped fields are converted. If a value cannot be converted, the field is reset and the debugger reports it. When a class is deleted, existing instances live on until released.

**UDTs** accept any change too. Existing variables, arrays and class fields holding the UDT get the new layout at once. Fields are matched by name and converted if their type is different, array elements are matched by index. References to them, such as `ByRef` parameters and `With`, follow. If the program has passed the address of such a value to outside code, that address is no longer valid, so the debugger prints a note after such an edit. It also notes how many values the new type could not hold.

### 6.4 Errors

On a run-time error the debugger stops at the failing line, before any `On Error` handler sees it. The user can:

- fix the code or a value and run the line again from its start; what the line already did, such as a call that succeeded, is not undone
- continue into the handler
- ignore that error number, or all errors that are handled, from then on

Errors that library code handles itself never stop the program. An error that nothing handles always does.

### 6.5 Protocol and front ends

Binary messages with a length prefix and a protocol version, described in `doc/DEBUG-PROTOCOL.md`. Conditions, watches and Immediate commands are compiled on the debugger side and sent as bytecode.

The console debugger, the window and later the IDE share the same debug client in Core. In `veb debug` the program gets its own console window, so its input and output do not mix with debugger commands. With `--inline` it writes to the console of the debugger and gets no input, which the tests use.

Phase 1 had a simple window in VB6. The IDE of phase 2 has taken its place.

## 7. Command line

| Command | Does |
|---|---|
| `veb run [file] [args]` | Compiles in memory and runs |
| `veb ide [file]` | Opens a program in the IDE, `veb-ide.exe` in the same folder |
| `veb debug [file] [args]` | Starts the console debugger; `--window` opens the IDE at the first statement, `--inline` runs the program in the same console |
| `veb build [file]` | Builds an EXE, or a DLL with `--dll`; `--windowed` for no console, `-o` for the output name, `--uncompressed` for bytecode that is not compressed |
| `veb check [file]` | Reports errors and warnings only. With `--x64` also where a `LongPtr` goes to a type that is too small for it |
| `veb test [file] [name]` | Runs every `Sub` whose name starts with `Test` and reports failures; the name can be a pattern of `Like` |
| `veb fmt [files]` | Fixes indentation and the case of keywords and names, as the VB6 IDE does; `--check` only reports, `--print` writes the result to the console |
| `veb new <name>` | Creates a folder with a starting `main.veb`, for an EXE or with `--dll` for a DLL |
| `veb import <project> [folder]` | Makes `.veb` files from a VB6 project or a group, `.vbp` or `.vbg`, in a new folder with the name of the project |
| `veb res <file>` | Makes a `.res` file from a list of icons, texts and other data; `-o` for the output name |
| `veb repl [file]` | Immediate window in the console; declarations and functions can be entered too |
| `veb disasm [file]` | Shows the bytecode, for work on VeryBasic itself |

Without a file name the commands use `main.veb` in the current folder. `run`, `debug`, `repl` and `test` run a program of 64 bits with `--x64` before the file. Errors are printed as `file(line,column): error N: text`, and the exit code is not 0 on failure. Run-time errors have the numbers of VB6, compile errors start at 1001.

Redirected output uses the code page of the console, so that `veb run x.veb | find "..."` works in cmd, and UTF-8 when there is no console.

Phase 3 adds `veb build --native`, with `--x64` and with `--cc` to choose the C compiler. Phase 4 adds native code made with Clang or Visual Studio, `veb build --native llvm` and `--native vs`, and `--cc-options` with more options for the C compiler.

Tests are procedures without parameters, public or private, in the file and in what it imports. `Main` and code outside procedures do not run. Each test starts with new module variables that have their initial values. It fails at a run-time error or at a `Debug.Assert` that is False, which no error handler gets.

`veb fmt` indents by 4 spaces, with `Case` under `Select Case`, and labels and `#If` at the start of the line. A name gets the case of its declaration. Unlike in the VB6 IDE, a local variable has no effect outside its procedure. Files with syntax errors are not changed.

`veb import` converts modules and classes. `main.veb` takes the place of the `.vbp`: settings become `Attribute App.*`, references and the libraries of ActiveX controls `Import Library`, conditional constants `#Const` in each file. Missing types are filled in from `DefInt` and the like, or as `Variant`, and files with API declares get `Option Declare Ansi`. The resource file is copied, and so is a `.tlb` file that the project names, when no library with its GUID is registered or the registered file is another one. When a file needs `LongLong` for VBA 7, all files get `#Const VBA7 = 0` and compile as in VB6. `Attribute App.ProjectName` keeps the name of the project when the code uses it, as in `Controls.Add("Shop.ucPrice", "ucNew")`. Forms and user controls become a file with their code, which is not changed, and one with their designer part. Pictures, lists and long texts come from the `.frx` file. Variables that VB6 declares by itself, because the file has no `Option Explicit`, get a `Dim` where VB6 creates them. A property or a control that does not exist is listed with its line. The result is compiled, and every error is a place to change by hand. An OCX that has no file in the standard library gets a file with a class for each of its controls, which has the name of its library, so `GridEX20.GridEX` is the control with the members of a form and `GridEX20.JSColumn` still a type of the library. The license key of a control is in this file, as VB6 puts it in the EXE. The OCX has to be registered on the computer.

Machine code that a program brings itself works on x86 as it is, the Modern Subclassing Thunk (MST), the subclassing code of Paul Caton and its descendants such as `ssc_Subclass`, in the VM and in built files. This code looks for the methods of an object in the table of its class. So a program with `ObjPtr` gets tables with the places of VB6: the methods of `IDispatch`, those of a form, a user control or a property page, public variables, three empty places for each `Implements`, public variables with events, public procedures, all others in the order of the source, and zero at the end. The first byte of a method is `E9` and that of a variable `81`, as in VB6. `ObjPtr` of a variable whose class others implement gives an address with the table of that class. In the other direction, a method is called through the table when the object is not one of the program, because `InitAddressOfMethod` of MST makes such objects. A method call costs about 0.5 ns more in these programs with native code, and others have no such tables. After an edit while the program is paused the methods stay at their places, and new ones come after them until the next start, because machine code can have their addresses.

`veb import` does not change this code, and it is for x86 only. `std\ModernSubclassing.veb` has the functions of MST without machine code, for new programs and for x64. Classes that call the previous window procedure themselves are the exception: they get `GetWindowLongW` and `SetWindowLongW`, because all windows here are Unicode.

In a procedure with `VarPtr` of a `ByVal` parameter that is not the last one, the parameters follow each other in memory as on the stack of VB6, which `CallInterface` in the shell controls of fafalone expects. The compiler copies them to a hidden UDT at the start, where each has at least 4 bytes and a `ByRef` one its address, and the procedure uses the `ByVal` ones there. `README.md` lists everything of this kind under Interpreter hacks.

What such code still cannot expect: that the form has a window while it creates its controls, so `UserControl.Parent.hWnd` is 0 in `ReadProperties`. Classes that a DLL gives to others keep the tables of their type library.

A group becomes one program: its startup project, and each project that this one uses in a folder of its own, joined with `Import Project`. So a user control of an OCX project can be on the forms of the others, and nothing has to be registered. A project is found by the path in the reference, by the name of the OCX or DLL that VB6 made from it, or by its name in forms and declarations. References to projects are followed without a group too. When the program creates objects by name, the other DLL and OCX projects of the group become a part of it too, with their names in front of their types. All others are listed and left out. Property pages are left out. Each project keeps its resource file.

An ActiveX designer, `.dsr`, becomes a class with its code and a designer part. The import knows no designer by itself and uses what VB6 has agreed with all of them. The designer reads its properties from the file. `IActiveDesigner` gives the class for the program and what this one loads, which is kept as bytes. A designer without it is its own class. `IProvideDynamicClassInfo` gives the members that the user has added: `rsOrders` of a `DataEnvironment`, or the sections and controls of a report. They become variables when their events are used, and otherwise properties. So the designer has to be registered where the project is imported, its class where the program runs, and such a program is only for 32 bits.

The object of the designer is a part of the object of the class, as in VB6: a variable `As DataReport` keeps both, and `TypeOf`, `Is` and `TypeName` see one object. `ActiveXDesigner` in `std\ActiveX.veb` does this, and `ActiveXDesignerForm` for one that has a window, so that `DataReport1.Show` and its events work. `test/import` compares `DataReport`, `DataEnvironment`, `UserConnection` and an add-in with VB6. `WebClass` and `DHTMLPage` work only inside of Internet Information Server and Internet Explorer and are left out. Different from VB6: `Unload` keeps the object of the name of the class until the program ends.

`veb repl` is built on live editing: what is typed is added to a hidden module of a running session. A declaration replaces an older one with the same name, and variables and objects keep their values. A declaration with errors changes nothing. With a file its declarations can be used too. The program gets no console input.

### Build outputs

- **EXE:** a copy of the stub with the bytecode added as a resource, plus icon and version information. A single file; its only dependency is the VB6 runtime, which is part of Windows. Line numbers are kept for error messages; the source text is not included. Bytecode of 16 KB or more is compressed in the same way as `Res.CompressedData`, which makes `veb-ide.exe` 1.1 MB smaller. Both directions use `cabinet.dll`, with files in memory. It needs `cdecl` callbacks, so what VB6 compiles runs `makecab.exe` instead and has code of its own to read the data back. The compressed bytes are the same.
- **ActiveX DLL:** the DLL stub plus bytecode and a generated type library. Classes marked with `VB_Exposed` are usable from VB6 and other languages, through both vtable and `IDispatch`.

More about DLL files:

- The library is named after the file. The ids of the library and its classes are calculated from their names, so a new build keeps them. The id of an interface also depends on its methods, so a program compiled with an older version gets an error instead of calling the wrong method.
- `regsvr32` registers the DLL for all users, or only for the current one without the rights for that. `regsvr32 /n /i:user` always chooses the current user.
- Public methods with UDT parameters are reported when building.
- Other programs do not get the events of the classes, cannot implement them, and do not see the enums. The DLL stays loaded until the process ends.
## 8. Phase 1 milestones

Debugging starts in M2, on a tiny language, because it shapes the VM the most. Each later milestone includes debugger support for what it adds.

| | Content | Done when |
|---|---|---|
| **M0** Foundations | Build scripts, opcode generator, test runner, `PROJECT-MAP.md`, `LICENSE` | One command builds everything and runs the tests |
| **M1** First slice | Typed variables, arithmetic, `If`, loops, procedures, `Console`; `run`, `check`, `disasm` | Small programs give the same output as when compiled with VB6 |
| **M2** Debug core | Host process, pipe, breakpoints, stepping, stack, locals, console debugger, live editing | Scripted sessions cover every row of 6.2 that applies, without a restart |
| **M3** Full language | All types, arrays, UDTs, enums, classes, error handling, `Import`, inferred types, function library | The language tests match the VB6 results |
| **M4** COM and API | `Declare` for DLL and OBJ files, `AddressOf`, linker with DLL output, type libraries, `Implements`, events in classes and modules, standard library | Events arrive from an external COM object; callback samples run, with `stdcall` (`EnumWindows`, a window procedure) and `cdecl` (`qsort`), also while being edited; `CDecl` functions are called from a DLL and from an OBJ file; `Console` is library code |
| **M5** Full debugger | Class migration, UDT growth, conditions, data breakpoints, error handling from 6.4, VB6 window | Every row of 6.1 is demonstrated in the window and covered by a test |
| **M6** Outputs | EXE and ActiveX DLL, linking into the stubs | A built EXE with an OBJ file runs on a clean Windows XP and creates no code at run time; VB6 uses a built DLL |
| **M7** Tools | `test`, `fmt`, `new`, `repl`, benchmark set | VeryBasic's own language tests run with `veb test`; Core source passes `veb check` |

`Console` is needed from M1 but depends on `Declare`, so it starts as native code and moves to the library in M4.

A short trial for the DLL stub was done in M4, because it is the least certain output (see section 11).

## 9. Later phases

### Phase 2 - Visual debugger and IDE

One window for both: the visual debugger is the IDE with a program running in it. It is written in VeryBasic, in `src/Ide`, and is an ordinary program built with `veb build`. Forms and controls come from `std\Forms.veb` and `std\ComctlLib.veb`.

```
veb-ide.exe  <-- pipe, lines of text -->  veb serve  <-- pipe, binary messages -->  veb host
windows, editor                       compiler and debug client                  the program
```

**Why a service.** The compiler and the VM share the tables of the current program, so a program that runs on the VM cannot have another one compiled in its own process. A second process also keeps typing smooth while a large program compiles, survives a crash of the compiler, and lets the IDE be debugged with VeryBasic itself. `veb serve` is native code; the IDE contains only user interface.

**Protocol.** Text in UTF-8, one message per line, fields separated by tabs, with `\t`, `\n`, `\r` and `\\` for these characters in a field. The IDE sends `<number> <command> <fields>`, the answer has the same number, and what happens in between, such as a stop, arrives with the number 0. The service posts a window message when there is something to read, so the IDE never polls. The format is described in `doc/SERVICE-PROTOCOL.md`, and its tests are ordinary `.test` files with the messages as input.

**Window.**

| Part | Content |
|---|---|
| Middle | Source files in tabs. Values of the variables of a stopped procedure stand in gray after the lines that use them |
| Left | Explorer: the open folder with its files, their classes and procedures, and the files of the program that are elsewhere |
| Right | Calls, variables as a tree that opens objects, UDTs and arrays, watches |
| Bottom | Immediate, errors, search results, output of `Debug.Print` |

Most keys are those of VB6: `F5` run, `F8` step into, `Shift+F8` over, `Ctrl+Shift+F8` out, `Ctrl+F8` to the cursor, `F9` breakpoint, `Ctrl+F9` next statement, `Shift+F5` end, `Ctrl+Shift+F5` restart, `Shift+F2` definition, for a name of a type library in the Object Browser, `Ctrl+F2` Object Browser, `Ctrl+Space` completion, `Ctrl+J` list of members, `Ctrl+I` parameters. `F10`, `F11`, `Shift+F11` and `F12` of newer tools work too.

**Editor.** An own control, drawn with GDI into a bitmap of the visible lines. It keeps the text as an array of lines with the state of the scanner at the end of each, so a change colors only what follows until the state is the same again. It has undo, selection, the mouse wheel, Unicode text through the input method, a margin with breakpoints and the current line, and underlined errors. It changes the indentation of a new line, but nothing the user has typed; names get the case of their declaration when the cursor leaves the line, as in VB6.

**Milestones**

| | Content | Done when |
|---|---|---|
| **I1** Service | `veb serve`: open files, errors after an edit, debug session, values, evaluation | A `.test` session covers each command |
| **I2** Editor | The editor control on the VM | A file of 20,000 lines scrolls and accepts typing with less than 20 ms for each redraw |
| **I3** Visual debugger | Main window, tabs, breakpoints, steps, calls, variables, watches, immediate window, values next to the code, edits while paused | Each row of 6.1 and 6.2 that applies is done with the mouse and the keyboard in a test on the separate desktop |
| **I4** Language help | Tree of files and procedures, completion, members, parameters, definition, references, rename | The same names are found as by the compiler, also with errors elsewhere in the file |
| **I5** Daily use | Find and replace, search in all files, new, open, save, recent files, build, `veb import`, settings, colors, high-resolution screens | The IDE is developed in itself |

All five are done. `veb debug --window` opens the IDE at the first statement of the program.

Not planned for phase 2: a form designer. The designer part of a form is an ordinary file, and the IDE shows it as such. A designer needs its own plan, see section 12.

### Phase 3 - Native code, x64 and self-hosting

```
 .veb --> bytecode --> C source --> OBJ --> linker (section 5) --> EXE or DLL
                       VeryBasic    any supported C compiler
```

**Why through C.** An optimizing compiler does the hard part, for x86 and x64 alike. VeryBasic does not depend on any one of them. The generated C can be read and debugged, and linking C OBJ files is already part of phase 1.

**What gets faster.** Number loops, byte arrays and parsing gain a lot. Code that spends its time in strings, `Variant`, COM or API calls gains little.

**From bytecode to C.** The evaluation stack is empty between statements and the type of each entry is known, so each entry becomes a C variable named after its depth and type, and each instruction one C statement. The C compiler removes the copies. Locals become C variables; those whose address is used stay in memory because C sees `&`.

| Bytecode | C |
|---|---|
| Procedure | `static int32_t p12(...)`: the result is an error number, the result of the function is the last parameter |
| `AddLong` | `if (vb_add_i4(a, b, &r)) goto fail;` with the check for overflow in the header |
| `LoadGlobal` | Memory of the VM at a fixed offset, so both see the same variable |
| Strings, `Variant`, objects, built-in functions | Calls of the functions the VM uses, through a table of addresses |
| `On Error`, `Resume` | The number of the statement in a variable and one `switch` at the end of the procedure, only in procedures that need it |

**Mixed programs.** Numbers are in C variables. Strings, `Variant`, objects, arrays and UDTs stay in the slots of the VM, and an instruction the generator does not know is executed by the VM on these slots, with one call. So every program can be built as native code from the start, and the generator becomes better one instruction at a time. The VM calls a native procedure through a small entry with the address of the arguments. The bytecode is always part of the built file, because the VM needs its tables.

**C compilers.** Five are supported:

| Compiler | Good for | Support level |
|---|---|---|
| Visual Studio | Best optimization with fast compiling | Full |
| Pelles C | Small optimizing compiler | Full |
| TCC | Comes with `veb` and is the default. Almost instant builds, no optimization | Full |
| GCC | Free optimizing compiler | Basic |
| Clang | Free optimizing compiler, `--native llvm` since phase 4 | Full |

- **Full** means every test runs with it on each change. **Basic** means the tests run before a release.
- The generated C is plain C99. Differences such as calling conventions and overflow checks are in one header file, and command lines are in one small table, so another compiler can be added without changing the generator.
- Only compiling to OBJ is left to the C compiler. Linking is always done by VeryBasic, so outputs have the same structure.
- C compilers silently call helper functions of their own, for example for 64-bit division. VeryBasic provides these under the names each compiler expects, or avoids what needs them.
- TCC writes ELF object files on Windows, while the others are expected to write COFF. The linker therefore gets a small ELF reader. This was seen in a trial with TCC 0.9.27; Visual Studio and Clang wrote COFF.
- Without `--cc`, the TCC that comes with `veb` is used, also when other compilers are installed, so the same source gives the same program on every computer. `--cc vs` or another name chooses an optimizing one.

To be checked: whether Pelles C output runs on Windows XP, and how good its code is.

**Milestones**

| | Content | Done when |
|---|---|---|
| **N1** Numbers | Table of compilers, `veb build --native`, `--cc` and `--emit-c`, header, generator for numbers, comparisons, jumps, module variables and calls, entries between VM and native code | `loop`, `calls` and `double` of the benchmarks run as native code with Visual Studio, GCC and TCC |
| **N2** Memory | Arrays, UDTs, strings, fields of classes, conversions, built-in functions, errors with `On Error` and `Resume` | Every benchmark is at least as fast as VB6 P-code |
| **N3** Everything | `Variant`, objects, events, late calls, `Declare`, `AddressOf`, DLL files | Every language test gives the same output as native code, and no procedure stays bytecode |
| **N4** Own runtime | The functions behind the table are rewritten in VeryBasic, with C where needed, so the VB6 runtime is no longer used. The linker writes a complete EXE or DLL without a stub | A built EXE imports only DLL files of Windows |
| **N4b** TCC inside | `libtcc` as a DLL that comes with `veb.exe`, built from source in the repository, the default for `--native` | `--native` works on a computer without a C compiler, and the native tests pass without `--cc` |
| **N5** x64 | Native calls, callbacks and linking for x64 | The language tests pass as x64 programs |
| **N6** Self-hosting | Core, the VM and the command line, converted to `.veb`, are compiled to native code by VeryBasic | The compiler built this way produces the same bytecode and C for its own source as the one before it. From then on VB6 is not needed, and an x64 debug host and the VM as a DLL for other programs can be built |

N1, N2 and N3 are done:

- Every benchmark is at least as fast as VB6 P-code, when an optimizing C compiler is used (`doc/BENCHMARKS.md`).
- Every language test gives the same output as native code with Visual Studio, GCC and TCC, and so do the DLL test and the tests of the IDE, when the IDE itself is built as native code.
- No procedure stays bytecode. `Collection` and most `Declare` functions are called directly from C. The first call of a `Declare` goes through the VM, which finds the function and sees a wrong calling convention.
- The VM still finds the members of late calls and the handlers of events.
- `veb build --unchecked` leaves out the checks for overflow of whole numbers and for array bounds.

N6 is reached for x86: `test/check-self.ps1` builds `veb.exe` with VeryBasic as native code. The new compiler writes the same C code for its own source and passes all tests. With `-Exe bin\own\veb.exe` it uses the stubs of N4, so nothing of VB6 is left in it, and it also writes the same C code for these stubs.

N4 is done, but the result is not the default yet:

- The runtime is the source of the VM, as VeryBasic compiles it to C, together with `src/Runtime`, which replaces the functions of `msvbvm60.dll`, and `src/Native/own.h`.
- `build/make-runtime.ps1` builds these stubs as `stub-x86.exe` and `stub-x86.dll` in `bin\own\Runtime`. They import only DLL files of Windows. All programs of `test/check-build.ps1` and the DLL of `test/check-library.ps1`, which a VB6 program uses, give the same output with them, as bytecode and as native code.
- Native programs are as fast as with the VB6 stub or faster. Of the 13 benchmarks as bytecode, 8 are faster than with the VB6 stub, `string` is the same and 4 are slower, `double` twice.

N4b is done:

- `third_party/tinycc` has the files of TCC that are needed, unchanged. They are from a commit of the `mob` branch, because the last release is from 2017. `third_party/README.md` says which one and how to take a newer one.
- `src/Native/veb-tcc.c` includes `libtcc.c` and exports one `stdcall` function: C code goes in, an object file and the text of the errors come out. `libtcc` itself is `cdecl`, which a `Declare` of VB6 cannot call.
- `build/make-tcc.ps1` makes `veb-tcc-x86.dll`, 316 KB, which needs no other files and imports only `kernel32.dll` and `msvcrt.dll`. Visual Studio, GCC or TCC can make the first `tcc.exe`. That one compiles itself and then the DLL, so the bytes of the DLL do not depend on the first compiler. If antivirus programs complain about it, Visual Studio can compile the DLL too.
- `--native` alone and `--cc tcc` use this DLL, a path as in `--cc c:\tcc\tcc.exe` runs that program. When the DLL is missing, the error says so, and no other compiler is taken silently.
- TCC does not optimize. Of the 13 benchmarks `variants` is slower than VB6 P-code with it, the others are as fast or faster.
- TCC is LGPL 2.1, so it stays a separate file that comes with its license. VeryBasic remains MIT, and built programs contain nothing of TCC.
- `test/check-tcc.ps1` builds with `--native` where no C compiler can be found. `check-build`, `check-library` and `check-self` run with the DLL, next to those with Visual Studio.

N5, programs for x64, is `veb build --x64`:

- **Files.** `stub-x64.exe` and `stub-x64.dll` in `bin\Runtime` are the same source as the stubs without `msvbvm60.dll`, so there is no x64 runtime of VB6 to replace. `veb.exe` has 32 bits and loads only DLL files with 32 bits, so `veb-tcc-x64.dll` is also one, which writes code for x64. `src/Core/mdElf.bas` reads its ELF files with 64 bits.
- **Addresses.** A program is not limited to the first 2 GB, because an x64 DLL is loaded by other programs, such as Office, whose addresses are higher. So `LongPtr` is a type of its own with its own instructions, `Win64` is `True`, and warning 2006 of `veb check --x64` shows where a `LongPtr` goes to a type that is too small for it.
- **Layouts.** A `Variant` has 24 bytes and a slot 32. In the source of the VM addresses are in `g_uMem.Pointers` and numbers in `g_uMem.Longs`; structures of Windows are described once, with `#If Win64`. Structures and methods of type libraries, which are made for x86, get their places from the compiler.
- **C code.** `vb_ptr` is for addresses and `vb_i4` for numbers.
- **Linker.** PE32+, relocations for AMD64, and one table of all functions for exceptions.
- **Tests.** `test/check-build.ps1 -X64` builds and runs the language tests, as bytecode and with `-Compiler tcc` or `vs`.
- **Running and debugging.** `bin\veb-x64.exe` is `veb.exe` from the same source, built with `--x64` by `build/make-x64.ps1`. `veb run --x64`, and the same for `debug`, `repl` and `test`, starts it in the same console. `test/run-tests.ps1 -X64` runs all tests with it. It has no C compiler of its own, so native code for x64 is built with `veb.exe`. In the IDE, Run > Program for x64 changes what a program is run, tested and built for. `veb-ide.exe` itself has 32 bits, its service is then `veb-x64.exe serve`.
- **Differences of Windows.** `x / 0` with Variants is error 11 there, and 6 in x86.

Pelles C is in the table but not tried yet.

Phase 4 has replaced the native code described here. The table of addresses, mixed programs, native code in the stubs and `src/Native/own.h` are gone; the C compilers, the linker, x64 and the compiler built by itself have stayed.

What needs care:

- **Same behavior as the VM.** VeryBasic rules are written out in the C code, such as error 6 on overflow, which plain C leaves undefined. The VM remains the only way to debug, so a program must not behave differently once it is native.
- **Floating point.** Compilers and bitness can differ in the last digits of `Single` and `Double` results. Compiler options are chosen to keep to the VM's results where possible, and the remaining differences are documented.
- **Errors.** `On Error` and `Resume`, including the release of strings and objects on the way out, follow the tables from section 5.
- **Depth of calls.** Native calls use the stack of the process. Error 28 comes from a check at the start of each procedure that calls others, not from a crash.
- **Windows XP.** A trial build with Visual Studio 2026 showed that its linker accepts XP as the target, but the standard C library pulls in functions XP does not have. Generated code therefore does not use that library.

### Phase 4 - Optimizing compiler

```
 .veb --> bytecode --> C source, with the runtime --> OBJ --> linker --> EXE or DLL without VM and bytecode
     \--> VM: run, debug, test, live editing
```

**Why.** The native code of phase 3 still lives in the world of the VM: strings, `Variant`, objects and UDTs are in its slots, objects are created by it, and the built file has the VM and the bytecode in it. All of this is there for debugging and live editing, which a native program does not have. In phase 4 a native program has no VM, no slots and no bytecode, and its code is made for speed only.

**What stays.** The VM and the debugger do not change. Bytecode stays the input of the C generator, inside the compiler only, so that both ways share one set of rules for types, conversions and the order of evaluation. Where it loses something that makes code faster, such as the bounds of a fixed array, this is added to it. `veb build` without `--native` makes the same files as before.

**Where time is lost now.** Larger versions of the benchmarks, x86, in ms with the start of the program, Clang 18, Intel Core i9-12900K:

| | TCC | Visual Studio | Clang | VB6 native |
|---|---|---|---|---|
| `loop` | 600 | 267 | 192 | 190 |
| `calls` | 403 | 242 | 252 | 139 |
| `double` | 717 | 197 | 132 | 1646 |
| `records` | 228 | 68 | 61 | 230 |
| `arrays` | 450 | 214 | 203 | 276 |
| `objects` | 322 | 157 | 166 | 699 |
| `variants` | 501 | 189 | 270 | 366 |
| `string` | 182 | 204 | 123 | 309 |
| Sum of an array of 1000 `Long`, 200,000 times | 633 | 285 | 126 | 138 |

Trials with C code changed by hand, with Clang:

- **Calls.** With an error that leaves the procedure at once, as in VB6, instead of an error number that each caller checks, and without `-mstackrealign`, `calls` needs 145 ms instead of 250. With the check of the stack it needs 163 ms. Leaving out only this check, or returning the result and the error in registers, gains nothing. The way back after an error was not part of the trial.
- **Arrays.** With the bounds as constants and the address of the data in a variable, the sum needs 78 ms instead of 126, with all checks. `--unchecked` needs 72 ms.

**Why not LLVM IR.** The object files of five benchmarks have the same instructions, whether Clang gets the C code or the unoptimized IR of it. So what counts is what the code says, and C can say it for Visual Studio and TCC too. IR would be a second generator and a second version of the runtime. It is looked at again after N10, and only if something measured cannot be expressed in C.

**Result.** All five milestones are done. A native program has no VM, no slots and no bytecode, `--native llvm` and `--native vs` make the fast ones, and no benchmark is slower than VB6 native code with `-O2`: `loop` and `calls` need the same time, the others from less than a tenth to two thirds of it (`doc/BENCHMARKS.md`). The language tests pass with TCC, Visual Studio and Clang, x86 and x64, and so do the tests of DLL files and those of the compiler built by itself.

**Tried with other programs.** Of 3668 projects from Planet Source Code 2341 import without changes. As native code TCC builds all of them for x86 and x64, and Clang 23 for x86, but 18 DLL files that have no class for others or use types that others cannot. 401 of them, which do nothing dangerous, ran for some seconds in the VM, with TCC and with Clang, and showed the same windows and errors, apart from what depends on the time and from programs that use memory they do not own.

**In the IDE.** File > Build asks for the file and the compiler: bytecode, TCC, LLVM or Visual Studio, with or without a PDB file. Help > Install LLVM asks GitHub for the releases of LLVM, because the last one often has no files for Windows yet, takes the newest setup for x64, compares its SHA-256 with the one that GitHub gives, and runs it with the rights that Windows asks for. Nothing is downloaded without a question. The IDE of a release is itself an optimized native program: it starts faster, needs about half of the processor time of the one with bytecode, and does not need `msvbvm60.dll`. It has 4 MB instead of 1 MB. After a crash it leaves a minidump in the folder for temporary files.

**PDB files.** `--pdb` writes one for debuggers and profilers of Windows. The C code has a `#line` for each statement, with a number instead of the file, and all C code of a statement is on one line. Visual Studio and Clang put the lines in their object files as CodeView, TCC as stabs. The linker takes only the lines from there, adds the addresses of all functions, and writes the file itself, with the names of the procedures instead of those in the C code. So all three compilers give the same file. It has no types and no variables. Procedures that an optimizing compiler has put into their callers are not in it, and 32-bit code keeps its frames, so that a debugger finds the callers.

#### How a native program works

| Topic | Phase 3 | Phase 4 |
|---|---|---|
| Values | Slots of the VM | C variables with the types of Windows: `BSTR`, `VARIANT`, `SAFEARRAY`, addresses of objects, structures |
| Runtime | Table of addresses in the VM | C functions in the same program, only those that are used |
| Objects | Created and destroyed by the VM | A constant table of methods for each class, made by the compiler |
| `Class_Terminate` | Waits in a list until the VM can run it | Called by the last `Release`, as in VB6 |
| Errors | A number that each caller checks | A list of procedures with something to release or a handler, and a jump |
| Built file | Stub with VM and bytecode | Only the program and the runtime it needs; no `msvbvm60.dll` |

**COM outside, direct calls inside.** Objects are COM objects for everyone else: `IUnknown`, `IDispatch`, one table for each interface, connection points, `IErrorInfo`. Inside the program a method is called directly when the class is known, with its result in a register, and small ones can be put into the caller. The tables point to small entries that turn an error into an `HRESULT`. Calling through the table everywhere, as VB6 does, would bring back the slow calls: `objects` needs 699 ms in VB6.

**Start and COM.**

- **EXE.** The start calls `OleInitialize`, runs `Main` and calls `OleUninitialize` at the end.
- **DLL.** The program that uses it initializes COM for its threads. The DLL never does this.
- **Runtime.** Nobody has to initialize it. `DllMain` does only what is safe there: no COM, no `LoadLibrary` and no code of the program. The first `DllGetClassObject` or new object on a thread prepares the module variables of this thread and runs `Main`.
- **Several DLLs** in one process have separate runtimes and use each other only through COM.

**Threads.** A class of a DLL lives in a single-threaded apartment, in one of two ways:

| | `Apartment` | `Single` |
|---|---|---|
| Objects live | In the apartment that creates them | In the main apartment of the process |
| Module variables | A copy for each thread, and `Main` runs for each of them, as in VB6 | One copy |
| Calls from other threads | Through a proxy, to the thread of the object | Through a proxy, all to the main thread |
| Clients in the multithreaded apartment | COM makes one apartment for all these objects | COM uses the main apartment |

- An EXE without threads of its own and a `Single` DLL use ordinary static variables. An `Apartment` DLL has the variables of the program and of the runtime in one block for each thread. A procedure that needs them gets its address once, with `TlsAlloc`, because `__declspec(thread)` does not work on Windows XP in a DLL that is loaded later.
- Reference counts are not atomic, because an object is only called on its own thread. An entry in a table that is called on another one returns `RPC_E_WRONG_THREAD`.
- Callbacks from threads without objects of the DLL are refused.
- A DLL with bytecode stays `Single`, because the VM runs on one thread. This difference is documented.

**Threads of an EXE.** VB6 programs that work on another thread keep the class for it in an ActiveX DLL. The new thread asks for it with `CLSIDFromProgID` and `CoCreateInstance`, which gives the DLL its variables for this thread, and `CoMarshalInterThreadInterfaceInStream` hands the object over to the first one. When all projects are in one EXE there is no DLL, so a native program does the same by itself:

- **Apartments.** Each thread that calls the program gets a block with its own module variables, as in an `Apartment` DLL, and it is freed when the thread ends. This makes module variables a little slower, so only programs with threads have it.
- **Starts.** On a new thread the initial values of module variables are not set, and they are all empty. The `Main` of an imported project runs with the first object of one of its public classes, as VB6 does it for a DLL. The code of the main file does not run again.
- **Own classes for COM.** `CLSIDFromProgID` and `CoCreateInstance`, from a `Declare` or from a type library, find the public classes of imported projects before those in the registry, under the same names as `CreateObject`.
- **Objects of other threads.** A variable of a class can hold a proxy for an object of this class that another thread has made. A public method that is called with one packs its arguments in Variants and goes through `IDispatch`, so arrays, texts and `ByRef` work, UDTs give error 13 and public variables of the class error 430. Classes of the standard library, such as forms, and interfaces that a class implements cannot be used like this.
- **Limits.** The program has to initialize COM on its thread and run a message loop there, as in VB6. An error that nothing handles ends the whole program. On Windows XP the memory of a thread stays until the end of the program.

#### Milestones

| | Content | Done when |
|---|---|---|
| **N7** Errors | A trial of the ways to leave a procedure after an error, measured with every compiler | One way is chosen and written down here with its numbers |
| **N8** No VM | Native programs with their own objects, late calls, events, type libraries, files, forms and DLL files | Every language test gives the same output without the VM, and the built file has no bytecode |
| **N9** No slots | Strings, Variants, objects, UDTs and arrays in C variables | The generated C has no slots and no stack of its own, and no test leaks |
| **N10** Speed | Arrays, loops, calls, reference counts, runtime compiled with the program, `veb build --native llvm` | No benchmark is slower than VB6 native code with `--native llvm` |
| **N11** One generator | The native code of phase 3 is removed | `--native` uses only the new code, also for the stubs, `veb-x64.exe` and the compiler built by itself |

All of them are done. The steps below are kept as they were planned, with what has turned out differently at the end of each milestone.

**N7 - Errors.** First, because it decides what every procedure and every call looks like.

1. Add larger benchmarks, long enough that the start of the program does not matter: calls that have strings to release, an error that is raised and handled in a loop, small methods, the sum of an array.
2. Generate three variants for the benchmarks:
   - error numbers as now, with less code around them;
   - a list of procedures that have a handler or something to release, and a jump to the last one. All others pay nothing. It works the same with every compiler;
   - exceptions of Windows, as in VB6. They need tables and helper functions of the C compiler that the linker does not support yet, and TCC may not have them for x86.
3. Measure them with TCC, Visual Studio and Clang, x86 and x64, including the cost of an error itself.
4. Choose. The second one is expected to win. It is only taken if `calls` gets close to VB6 while `string` and `objects`, which are faster than VB6 now, do not lose what they have. Otherwise error numbers stay.
5. The line for the error message is passed where the error is raised, so it costs nothing without an error. An error in the standard library still shows the line of the program that called it.
6. An error never passes code of others: callbacks and entries of COM tables always end it.

**Decided: a list and a jump.** Procedures that own something put a frame into a list: the frame before it and a constant table that says where strings, objects, Variants and arrays are. An error goes through this list and releases what the tables name, without going back into the procedures, and jumps only to one with `On Error`. All other procedures have no code for errors of others, and their result is in a register. In ms, from C code written by hand:

| | codes x86 | list x86 | codes x64 | list x64 |
|---|---|---|---|---|
| Recursive calls | 41 | 27 | 42 | 29 |
| Short strings | 89 | 85 | 72 | 48 |
| Methods of an object | 77 | 62 | 55 | 46 |
| A `String` variable to release, 20 million calls | 96 | 86 | 85 | 96 |
| `On Error` in the procedure, 20 million calls | 56 | 75 | 43 | 94 |
| 1 million errors that are handled | 38 | 41 | 25 | 29 |

This is Clang, Visual Studio gives nearly the same. Only entering a procedure with `On Error` costs more, 1 to 2.5 ns. The jump keeps the registers as `setjmp` does, with a few lines of machine code in the header, so it needs nothing from the C library and works with every compiler. The exceptions of Windows were not tried any more: they would need more of the linker and cannot be faster than a frame of two values.

What follows from it for the C code:

- Values that have to be released are in one structure of the procedure, `frame`, whose first part is `vb_frame`. What an expression has not used yet is named by its position, `frame.f.position`, which is only written before a call while there is such a value.
- In a procedure with `On Error` all variables are in `frame`, and each statement writes its number for `Resume`.
- Functions of the runtime return an error number, and the code after the call raises it, so the line is known there. Before a call of the standard library the program writes the line to one variable.
- An argument passed `ByVal` belongs to the caller, who keeps it until the call ends. A procedure that changes such a parameter makes a copy at its start.

**N8 - No VM.** The option `--runtime`, which builds the stubs, already makes C code without the VM. Of the 162 language tests and benchmarks 138 were tried with it as far as C code, and 54 of them miss nothing that the generator knows about. They were not linked or run. What is missing most: `NewObject`, `CallLate`, `EnsureObject`, `CastObject`, `TypeOf`, `StoreSink`, `LateRef`, methods of type libraries, `Get` and `Put`.

1. **Start.** EXE without a stub from an ordinary program, with icon, version, manifest, command line and the message for an error that is not handled. The runtime is `src/Runtime` and `src/Native/own.h`, linked with only what is used. For TCC it comes as finished object files, so building stays fast.
2. **Tests.** `test/check-build.ps1` gets a switch for the new code and a list of tests that cannot pass yet. The list only gets shorter.
3. **Classes.** Tables of methods, fields, `New`, `As New`, `Class_Initialize`, `Class_Terminate` from the last `Release`, `Is`, `TypeOf`, `TypeName`, `Collection`.
4. **`Implements`.** A table for each interface and `QueryInterface`.
5. **`Declare`, `AddressOf` and type libraries.** Direct calls through import tables or on first use, methods of interfaces, objects from outside.
6. **Late calls.** `IDispatch` of the program's classes with names known at compile time, default members, `CallByName`, named and missing arguments.
7. **Events.** Of the program's classes, with direct calls of the handlers, and of COM objects with sinks and connection points.
8. **The rest.** Files, `Like`, ANSI conversions of UDTs, control arrays, `Debug.Print`, and what the list of tests still shows. After this forms and the whole standard library work.
9. **DLL.** Class factory, tables, type library, registration with `ThreadingModel`, `IErrorInfo`, the two steps of the start, module variables for each thread. A test client with several apartments of both kinds, next to those in VB6 and `client.vbs`.
10. **Check with VB6** what happens to objects in module variables when their thread ends. `DllMain` cannot release them.

What turned out differently:

- The internal option was replaced by `--native` at the end, and the runtime is compiled with every program instead of coming as object files. With TCC this is still fast.
- **Objects at the end of a thread.** VB6 does not run `Class_Terminate` for objects in module variables when their thread ends. A native DLL does the same: it frees the memory of the thread and leaves the objects.
- **Errors in `Class_Terminate`** end the program, as in VB6.
- **The client for threads** is a VeryBasic program with a small C file, `test/library/threads.veb`, so `test/check-threads.ps1` needs no other compiler. It finds the class through a manifest and registers nothing.
- **Access violations** in an object of another program are an error that `On Error` catches, for x86 only, as in the VM.

**N9 - No slots.** The helper functions take addresses already, so most of them stay when a value moves from a slot to a C variable.

1. Strings and temporary strings, with one owner that is known at compile time.
2. Variants as structures.
3. Objects. A parameter or a temporary value takes a reference only when the object could go away during its use.
4. UDTs as C structures, and the descriptors of fixed arrays.
5. Variables passed `ByRef`, which are now in memory of the VM, become `&` of a C variable.
6. In procedures with `On Error` the variables have to be right after a jump. Only those are kept in memory.
7. The stack of the VM and its limits are gone. Error 28 comes from the stack of the process.

What turned out differently: Variants and UDTs with something to release stay in `frame`, because the list of procedures has to reach them after an error. Numbers and borrowed objects and texts are C variables. `test/check-leaks.ps1 -Native` counts what is left at the end of each test.

**N10 - Speed.** Each step is measured before and after, and is left out if it gains nothing.

1. **Arrays.** Constant bounds and element sizes for fixed arrays. For others the descriptor is read once and again after `ReDim`, `Erase` or a call that could change it. A check of the bounds before a loop instead of in it, when nothing in between can be seen from outside.
2. **Loops.** The direction of `For` is known for a constant step, and no check for overflow is made where the limits exclude it.
3. **Calls.** No check of the stack in procedures that call nothing. The stack is aligned only where Windows calls the program, not in each procedure. Small procedures and methods in their callers.
4. **References.** No `AddRef` and `Release` pairs around calls with a local variable that nothing else can change.
5. **Runtime.** With an optimizing compiler the C code of the runtime is compiled in one file with the program, so that its functions can be put into the callers. The linker needs no link-time code generation for that.
6. **`veb build --native llvm` and `--native vs`.** The parameter says which compiler makes the code. Without it `--native` is TCC and a fast build. A compiler that is not installed is an error, and nothing else is taken silently. `--cc` still takes any other compiler by name. Clang is not part of `veb`: `clang.exe` alone has 120 MB.
7. **Clang gets full support.** All language tests, the DLL tests and the compiler built by itself run with it, x86 and x64.

**Size.** Clang and GCC get `-Os`. Visual Studio stays at `/O2`, because `/O1` makes `calls` and `variants` about twice as slow. Compared with `-O2` a procedure with texts, Variants and `On Error` has 2.2 KB of code instead of 3.9, VB6 needs about 1. Three of 14 benchmarks are slower: `sum`, which `-O2` unrolls, `late`, and `calls`, which needs 124 ms instead of 107 and is the only one slower than VB6, 109. The rest of the difference to VB6 are the fast ways for texts, Variants and arrays, which are in the procedure and not in a call of `msvbvm60.dll`, the tables for errors, and the runtime, which is in the file. `--cc-options -O2` gives the last part of the speed back.

What was left out: checks of bounds before a loop instead of in it. `sum`, where they would help most, needs 42 ms with the checks in the loop and 108 in VB6. LLVM IR is not needed either, because nothing measured was impossible to say in C.

**N11 - One generator.** The table of addresses in `native.h`, the entries between VM and native code and their part of the stubs are removed. The stubs without `msvbvm60.dll` and `veb-x64.exe`, which have the VM in them because it is their program, are made with the new generator. The stubs with the VM are only for bytecode. `doc/BENCHMARKS.md`, `README.md` and the section about phase 3 are brought up to date.

What needs care:

- **Two implementations.** Late calls, events and objects exist in the VM and in the runtime. Every language test runs both ways, and a difference from VB6 found in one is tested in both.
- **`Class_Terminate` at another moment.** In the VM it waits for the end of an instruction. Tests with VB6 decide what is right, for the order and for errors in it.
- **`Collection`.** Native programs for x86 no longer use the one of VB6. The own one has the same interface, so it can be passed to components made with VB6.
- **Size.** A program with forms has the whole runtime. The size of the built files is recorded with the benchmarks.

### Possible later: own native code generator

If depending on C compilers becomes a burden, VeryBasic can generate machine code itself, with simple optimizations. The bytecode would not change, and the C output would serve as the reference. Not decided.

### Possible later: tasks and channels

Procedures that run at the same time and pass values to each other, as in Go. Postponed: it makes some programs more comfortable to write, such as a form that stays alive during long work, but opens no new kind of program, and imported VB6 code gains nothing. The price is work in the compiler, the VM, the runtime, the debugger and the tests. It is worth another look when a real program needs it that a `Timer` or a second process does not serve well.

```vb
Private WithEvents m_chFound As Channel(Of String)

Private Sub cmdFind_Click()
    Set m_chFound = New Channel(Of String)
    Call New FindFiles(txtFolder.Text, m_chFound)
End Sub

Private Sub m_chFound_Arrived(ByVal Value As String)
    lstFound.AddItem Value
End Sub
```

The design so far:

- **Tasks.** `Call New Proc(...)` starts a thread, `Set oTask = Call New Proc(...)` also gives its `Wait`, `Result` and `Cancel`. An error in the task is raised by `Wait`. A task is never killed.
- **No shared memory.** Each task has its own module variables, as each thread of an `Apartment` DLL has now. So there are no locks, and reference counts stay as they are. Programs without tasks pay nothing.
- **Channels.** `Channel(Of Type)`, also `Channel(Of Variant)`, with the syntax of twinBASIC but without generics. `Send`, `Receive`, `Close`, `For Each` until it is closed, and a `Size` after which the sender waits. After `Close` the values left are still received, and `Send` is an error.
- **`Select Channel`** waits for several channels, with `Case chLines.Receive(sLine)`, `Case chOut.Send(sNext)`, `Case chLines.Closed`, `Case After 500` and `Case Else`.
- **Events.** `Arrived` and `Closed` of a channel and `Done` and `Failed` of a task come through the message loop, so a form never waits.
- **What can be sent.** Values, arrays and UDTs are copied. Objects are not shared. Later `Move` can hand over an array or an object of a class of the program that nothing else holds, and the sender is left with `Nothing`. Forms, controls and outside COM objects stay on their thread.
- **VM.** Tasks take turns on its one thread, with the same results but no more speed. Only native programs run them on several processors.

The IDE does not need this to stop waiting for `veb serve`. There it helps to measure which questions take over 50 ms, to ask the frequent ones without waiting for the answer, and to end a check of the program as soon as newer text arrives.

## 10. Testing

- **VB6 as the reference.** Tests that are also valid VB6 are compiled and run with VB6 once, and the output is stored with the test. New syntax has hand-written expected output.
- **Debugger sessions.** Text scripts for the console debugger: run to a line, edit, step, compare variables and position.
- **Random edits.** Programs are paused at random points, edits that do not change what they do are applied, such as moved procedures and new variables, blocks and calls, and the output is compared with an ordinary run.
- **Native builds.** From phase 3 on, every language test runs both on the VM and as native code, and the results must match. Since phase 4 this compares two implementations.
- **Leaks.** After each test the VM checks that all strings, arrays and objects were released.
- **Speed.** A small benchmark set is recorded from M1 on, with VB6 P-code as the comparison.
- **Windows XP.** Built EXEs are tried on a real XP installation or virtual machine from M6 on.

## 11. Risks

| Risk | Answer |
|---|---|
| Live editing does not fit the VM and is patched in late | It is built in M2, before the language grows |
| The VB6 VM is too slow for the IDE | Benchmarks in every milestone from M1, where the VM needs mostly 2 to 5 times the time of VB6 P-code, more for array elements and `Variant` arithmetic (`doc/BENCHMARKS.md`); compiling and debugging stay native, in their own process. The IDE is an ordinary program, so it can be built as native code from N2 on |
| ActiveX DLL output: a VB6 stub cannot easily export classes that exist only in bytecode | A trial in M4 showed the way: the first call of `DllGetClassObject` of a VB6 DLL starts the runtime and runs its `Sub Main`, and from then on procedures of the DLL can be called through their address. The linker adds exports that do this and then call the stub |
| Enlarging UDTs while outside code holds a pointer | Address use is tracked where possible, and the user is warned |
| Five C compilers multiply the testing | Two support levels, one header for all differences |
| Native code behaves differently from the VM | Generated from the same bytecode, one written specification, every test runs both ways |
| The VM and the runtime of native programs become different with time | Every language test runs with both, and `--native` is part of the short tests of each build |
| VB6 code with ANSI declares is pasted in and passes the wrong kind of string | Warning in `veb check`, `Option Declare Ansi` |
| A callback has the wrong calling convention and crashes the program | Warning in `veb check`; in the debugger only the host process ends |
| An OBJ file relies on something the linker does not support | Reported when compiling, not when running |
| Core uses something VeryBasic does not support | Checked by the build from M3 on |
| Antivirus false alarms on built EXEs | OBJ code and stubs are normal sections, bytecode is a normal resource, no code is created at run time, and files can be signed after the build. Unsigned new files can still be flagged |

## 12. Open questions

Work can start with the proposed answers. The last column shows when each one becomes hard to change.

| | Question | Proposed | Needed by |
|---|---|---|---|
| 1 | Can programs use the editor control of the IDE | Yes, as a later addition to the standard library | Phase 2 |
| 2 | Can one `veb build` produce several outputs, or is there a file that lists them | No, one file per build | M6 |
| 3 | Can overflow and array bounds checks be switched off in native builds, as in VB6 | Yes, but they are on by default | N2 |
| 4 | Does the IDE get a form designer | Not for now | |
| 5 | How do the classes of a native DLL use threads when nothing is said | Decided: `Apartment`, as in VB6; `Single` with `Attribute App.ThreadingModel` | N8 |
| 6 | Can native programs for x86 do without `msvbvm60.dll` and its `Collection` | Decided: yes, they have the runtime of VeryBasic | N8 |
