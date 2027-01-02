# VeryBasic

A language based on the VB6 core, with its own compiler, interpreter and debugger. Source files (`.veb`) are compiled to bytecode and run at once, or built into a single EXE or an ActiveX DLL.

The debugger comes first. While a program is paused you can change any line, add, delete or change functions, UDTs and classes, and carry on from the same place. An edit never ends the session, and a crash in the program never takes down the debugger.

**Status:** the language, the debugger and the command line tools work. The IDE edits, debugs and builds programs. Native code works without installing a C compiler, and is mostly faster than that of VB6 with an optimizing one. What comes next is in [PLAN.md](PLAN.md).

## Example

```vb
Private WithEvents m_oAccount As cAccount

Class cAccount
    Event Changed(ByVal Balance As Currency)
    Private m_cyBalance As Currency

    Public Sub Deposit(ByVal Amount As Currency)
        m_cyBalance = m_cyBalance + Amount
        RaiseEvent Changed(m_cyBalance)
    End Sub
End Class

Sub Main()
    Dim nCount = 3
    Dim lIdx As Long

    Set m_oAccount = New cAccount
    For lIdx = 1 To nCount
        m_oAccount.Deposit 10 * lIdx
    Next
End Sub

Private Sub m_oAccount_Changed(ByVal Balance As Currency)
    Console.WriteLine "Balance: " & Balance
End Sub
```

## Getting started

The ZIP of the [latest release](https://github.com/wqweto/VeryBasic/releases) has everything and needs no installation: put its folder anywhere and start `veb-ide.exe`, or add the folder to the `PATH`:

```
veb new hello
cd hello
veb run
veb test
veb build
```

| Command | Does |
|---|---|
| `veb run [file] [args]` | Runs a program |
| `veb debug [file] [args]` | Runs it in the console debugger, or in the IDE with `--window` |
| `veb ide [file or folder]` | Opens a program or a folder in the IDE, `veb-ide.exe`, where it is edited and debugged |
| `veb build [file]` | Makes an EXE, or an ActiveX DLL with `--dll`. It has the icon of VeryBasic if `Attribute App.Icon` does not name another one. With `--native` as native code, which has no bytecode and no VM in it, made by TCC, a C compiler that comes with `veb`. `--native llvm` and `--native vs` make the fastest code, with Clang or Visual Studio if they are installed. `--cc` names any C compiler: `vs`, `gcc`, `clang`, `pelles` or a path. `--cc-options "-O2 -march=native"` adds to its command line, where veb asks Clang and GCC for small code (`-Os`), which is nearly always as fast. `--pdb` adds a PDB file with the procedures and lines of the `.veb` files, for debuggers and profilers of Windows. With `--x64` for 64-bit Windows, where `LongPtr` has 64 bits and `#If Win64` is true |
| `veb repl [file]` | Runs statements and declarations while they are entered |
| `veb test [file] [name]` | Runs the tests, which are procedures like `Sub TestName()` |
| `veb check [file]` | Reports errors and warnings without running |
| `veb fmt [files]` | Fixes indentation, spaces and the case of names as VB6 does |
| `veb new <name>` | Creates a folder with a new program |
| `veb import <project> [folder]` | Makes `.veb` files from a VB6 project or a group of projects, `.vbp` or `.vbg`, also from its forms, user controls and ActiveX designers, such as `DataReport` and `DataEnvironment`, and lists what has to be changed by hand |
| `veb res <file>` | Makes a `.res` file from lines such as `Attribute Res.Icon(1) = "shop.ico"` |

Without a file the commands use `main.veb` in the current folder. `run`, `debug`, `repl` and `test` run a program of 64 bits with `--x64` before the file, for example `veb run --x64 shop.veb`. In the IDE this is Run > Program for x64. `veb help` shows the options.

File > Build in the IDE asks for the file and for what to compile to: bytecode, or native code with TCC, LLVM or Visual Studio, also with a PDB file. The toolbar shows how far loading, compiling and building are. Help > Install LLVM downloads the setup of Clang from GitHub, compares its hash with the one there and runs it. A build with LLVM offers the same when it is not installed.

## Editing a paused program

`Discount` below takes 1% instead of 10%. The session stops inside it, corrects the line and continues, without starting again:

```
> u 2
Breakpoint
Discount, line 2: Discount = Price * 0.01
> l
  Price As Double = 200
  Discount As Double = 0
> e 2     Discount = Price * 0.1
Discount, line 2: Discount = Price * 0.1
> ? Discount(50)
5
> c
You pay 180
The program has ended with exit code 0
```

The debugger also has:

- breakpoints with a condition or a hit count, or that only log a message
- data breakpoints, which stop when a variable changes
- a stop at the line with an error, even under `On Error Resume Next`, or only at errors that the program does not handle, with a list of errors to ignore
- Set Next Statement, also in the procedures that have called the current one, watches and an Immediate window that can call the functions of the program

## The IDE

`veb ide` opens an editor with the debugger in the same window. It is written in VeryBasic, in [src/Ide](src/Ide), and has:

- an explorer with the files of the open folder, and the classes and procedures in them
- the keys of VB6 for running, steps and breakpoints, those of newer tools work too
- edits while the program is stopped or runs, with the values of variables next to the lines that use them
- names, parameters and declarations while typing, all uses of a name, and renaming
- each line written as VB6 does it when the caret leaves it, with the case of names as they are declared
- find and replace, also in all files of the program
- files that another program changes are loaded again at once, with a question first when they have changes that are not saved
- build, tests, formatting and import of VB6 projects from the menus, with their progress in the toolbar

## Build times

For a program with 1,060,719 lines:

| | Lines | |
|---|---:|---:|
| Code | 601,004 | 57% |
| Comments | 218,971 | 21% |
| Layout and attributes | 181,681 | 17% |
| Empty | 59,063 | 6% |

A complete build into a single EXE, on an Intel Core i9-12900K with 32 GB. The memory is that of `veb` and of all C compilers that run at the same time.

| `veb build` | Time, min:s | Size | Peak memory |
|---|---:|---:|---:|
| `--uncompressed`, bytecode | 0:22 | 85.73 MB | 1.68 GB |
| bytecode, compressed | 0:52 | 15.13 MB | 1.60 GB |
| `--native`, TCC | 0:57 | 303.19 MB | 2.24 GB |
| `--native --pdb`, TCC with a PDB file of 91.54 MB | 1:13 | 303.19 MB | 2.65 GB |
| `--native llvm`, Clang 18 with `-Os` | 4:58 | 223.39 MB | 2.85 GB |
| `--native vs`, Visual Studio with `/O1` | 5:26 | 204.22 MB | 8.17 GB |

## Speed

Hashes and ciphers in plain VB6 from [wqweto/SHA256](https://github.com/wqweto/SHA256), compiled by all three from the same files, in MB/s on an Intel Core i9-12900K. More is better. All builds are optimized, without checks of `Long` overflow and array bounds, VeryBasic with `veb build --native llvm --unchecked --cc-options -O2`.

| | VB6 | VeryBasic x86 | VeryBasic x64 | twinBASIC x86 | twinBASIC x64 |
|---|---:|---:|---:|---:|---:|
| `sha256` | 38.9 | 182 | 159 | 303 | 339 |
| `md5` | 232 | 347 | 358 | 579 | 716 |
| `sha1` | 109 | 343 | 334 | 420 | 408 |
| `sha512` | 22.6 | 36.2 | 39.1 | 252 | 524 |
| `sha3-256` | 59.5 | 110 | 128 | 128 | 170 |
| `blake3` | 86.6 | 214 | 300 | 247 | 522 |
| `ascon-hash` | 36.1 | 60.7 | 62.2 | 119 | 158 |
| `aes-128-cbc` | 327 | 421 | 475 | 402 | 438 |
| `aes-128-gcm` | 227 | 292 | 200 | 272 | 165 |
| `chacha20` | 37.9 | 324 | 388 | 230 | 349 |
| `chacha20-poly1305` | 24.0 | 78.1 | 61.3 | 46.7 | 55.1 |

For twinBASIC the modules use its operators for shifts and rotations. VeryBasic compiles the code for VB6, finds the functions that shift and rotate with `And`, `*` and `\`, and puts the instruction of the processor in their place. Where there are two modules for an algorithm, the faster one counts for each compiler. `aes-128-gcm` has machine code of its own for x86 and none for x64. With the checks, as `--native llvm` alone makes them, `sha256` has 24.6 MB/s. All algorithms and builds are in [doc/BENCHMARKS.md](doc/BENCHMARKS.md#crypto-modules).

## Compared to VB6

What works as in VB6: error handling, classes, events and `Implements`, also of interfaces from type libraries, forms, MDI forms, menus, user controls, data binding, DDE, `Printer` and the controls of VB6 itself (`Import "std\Forms.veb"`), the controls of `comctl32.ocx` (`Import "std\ComctlLib.veb"`), `CommonDialog` (`Import "std\MSComDlg.veb"`), `RichTextBox` (`Import "std\RichTextLib.veb"`), `DTPicker`, `MonthView`, `UpDown`, `Animation` and `FlatScrollBar` (`Import "std\MSComCtl2.veb"`), the OLE container (`Import "std\OleContainer.veb"`), controls from other OCX files (`Import "std\ActiveX.veb"`), `Declare`, `AddressOf`, COM objects, `Variant`, also with UDTs, `GoSub`, and the function library. Strings, arrays and UDTs have the same layout in memory. Test programs that are also valid VB6 are compared with the results of VB6.

What is new:

- any number of classes in a file, and `WithEvents` in modules and for arrays
- classes in several files with `Partial Class`
- files joined with `Import` instead of a project file, `Import Project` for a library with names of its own, and settings such as title and version in `Attribute App.*`
- initial values, `Dim lCount As Long = 5`, and variables that take their type from one, `Dim nCount = 5`, in procedures and outside of them
- arrays with values, `Dim aSizes() As Long = Array(16, 32)`, constants that are arrays, and bytes as long hexadecimal numbers, `Array(&H1234567890ABCDEF)`
- `Declare` for `cdecl` functions and for C code in `.obj` files, which become part of the EXE
- threads in one native EXE, with `CreateThread` and the classes of imported projects, for which VB6 needs an ActiveX DLL
- `cdecl` callbacks, and callbacks to a method of an object, `AddressOf Me.WndProc`
- 4 GB of memory for a program of 32 bits, `Attribute App.LargeAddressAware = True`
- `AddressOf` in any expression, `uClass.lpfnWndProc = AddressOf WndProc`, without a function that only returns its argument
- a UDT read as another type, `ShowFirst ByVal VarPtr(uSecond)`, without `CopyMemory`
- `LongLong`, a whole number of 64 bits, for x86 too, with `CLngLng`, literals such as `&HFFFFFFFFFF^` and functions of Windows that need one
- `Return lSize` in a function, which gives the result and leaves it, as in C. `GetSize = lSize` works too
- names with any characters in brackets, such as `[First Name]`, and class members named with reserved words, such as `Next`
- `Console` for Unicode input and output
- forms are ordinary code: `fMain.veb` has the code of a form, and `fMain.designer.veb` its controls with their properties
- resource files, such as those of VB6 projects, named in `Attribute App.ResFile` or made with `veb res`, which can compress the data. `LoadResString` keeps all Unicode characters

What is different:

- Every variable has to be declared, with a type or, unless it is a field, with an initial value.
- `Declare` passes Unicode strings. `Declare Ansi` does what VB6 does, and `Option Declare Ansi` sets it for a whole file.
- The operands of an expression are calculated from left to right. VB6 does the same with most types, but with `Double`, `f() ^ g()` calls `g` first, and the order for `Is` depends on whether it compiles to native code.

What is missing:

- a visual form designer
- editing a document inside of an OLE container, it opens in its own window
- arrays of UDTs in a `Variant`

## Interpreter hacks

Many VB6 programs depend on how VB6 and its runtime lay things out in memory, or bring machine code of their own. VeryBasic takes the same shape where such code looks. Most of it is for programs of 32 bits, where this code comes from, and what costs time is only in programs that need it.

| What programs do | What VeryBasic does for it |
|---|---|
| Read and write strings, arrays and UDTs with `CopyMemory`, `VarPtr` and `StrPtr` | A `String` is a `BSTR`, an array a `SAFEARRAY` and a `Variant` a `VARIANT`, and UDTs have the alignment of VB6. |
| Put another address in the descriptor of an array, to see foreign memory as its elements | The data of an array is always found through its descriptor, also that of an array with a fixed size. `VarPtr` declared for arrays from `msvbvm60` works for x64 too, where there is no such DLL. |
| Read the keys of a `Collection` from its memory after `ObjPtr` | The list of items and the tree with their keys have the layout of VB6. |
| Look for methods in the table of an object, as the Modern Subclassing Thunk (MST), the subclassing code of Paul Caton and `ssc_Subclass` do | In a program with `ObjPtr` the objects have tables with the places of VB6: the methods of `IDispatch`, those of a form, a user control or a property page, public variables, three empty places for each `Implements`, public variables with events, public procedures, then all others in the order of the source. The code of a method starts with the byte `E9` and that of a variable with `81`, by which such code tells them apart. |
| Take `ObjPtr` of a variable with a class that the object implements | It gives another address than that of the object, whose table has the methods of this class. |
| Call a method of an object that machine code has made from the table of another one, `InitAddressOfMethod(Me, 5).WndProc(0, 0, 0, 0, 0)` | When the object is not one of the program, the call goes through its table and not straight to the procedure. In native code this check costs about 0.5 ns. |
| Keep the address of a method while the program is edited in the debugger | Methods stay at their places in the table, and new ones come after them until the next start. |
| Take the address of the first parameter and find the others after it, as in `CallInterface` | In a procedure with `VarPtr` of a `ByVal` parameter that is not the last one, the parameters are copied to where they follow each other as on the stack of VB6, each with at least 4 bytes. |
| Run machine code from an array, a string or memory of `GlobalAlloc` | A native EXE lets Windows protect its data from being executed. One for x86 whose own code uses `VarPtr`, `ObjPtr` or `StrPtr` does not ask for this, like all programs of VB6. |
| Write a jump to machine code over a procedure, whose address comes from `AddressOf`, and then call the procedure | In a native program with `VirtualProtect` the calls of such a procedure look if its code has changed, and then go there. |
| Replace the table of an interface with one in an array, or make an object from a table alone, as VBCCR does for `IOleInPlaceActiveObject` | Calls through an interface of a type library look at its table each time, also when it belongs to an object of the program. |
| Call the previous window procedure directly with what `GetWindowLongA` returns | All windows are Unicode, and for these it is not an address. `veb import` writes `GetWindowLongW` and `SetWindowLongW` in files with `ObjPtr` that do not use `CallWindowProc`. This is the only such change in the source. |
| Put user controls that VB6 has compiled on a form. They call the methods of the form by their places in its table | With such controls the objects have tables of this size, whose methods return an error. |

What does not work: the machine code itself is for x86, so a program for x64 needs something else, for example `std\ModernSubclassing.veb`, which has the functions of MST without machine code. A form has no window while it creates its controls, so `UserControl.Parent.hWnd` is 0 in `ReadProperties`. The controls of a form are made before its `Form_Initialize`, in VB6 they come after it. Classes that a DLL gives to other programs have only the table of their type library. Built files never make code at run time themselves, only the machine code of a program does.

## Limits

- Programs of 32 bits with bytecode need the VB6 runtime, which is part of Windows. Native programs and those of 64 bits, made with `--x64`, do not.
- The objects of a DLL with bytecode are all on the first thread. In a native DLL each thread has its own objects and module variables, as in VB6, unless it has `Attribute App.ThreadingModel = "Single"`.
- Only native programs can run code on threads that they start with `CreateThread`. Each thread has its own module variables, and its objects are used through COM. In a program with bytecode `CreateThread` gives an error.
- Windows XP is the oldest version.
- An access violation in an object of another program is an error that `On Error` catches, as in VB6, only in programs of 32 bits. One of 64 bits ends.
- Of 3668 VB6 projects from Planet Source Code, 2782 (76%) import and compile without changes. Of the other 886, 707 need type libraries or OCX files that are not on the test computer, such as DirectX 7 and 8, 45 have missing files, and 113 do not compile in VB6 either. Of the projects that VB6 compiles on this computer, as far as tried, one does not compile here.
- A tool clicked through 540 of these projects, those that do nothing dangerous and that VB6 compiles too: each control, some points, the menus, up to 30 steps. It compared the windows, controls and texts after each step with those of the same EXE from VB6. In 349 all of it is equal, and 52 differ between two runs of VB6 itself. 121 look different somewhere, 39 of them by one or two pixels. 8 stop with an error that VB6 does not give, and 10 end earlier or are slower.
- Without `--native`, most programs of `test/bench` take 1.2 to 6 times as long as VB6 P-code, and `Variant` arithmetic more. As native code all are at least as fast as P-code. With `--native llvm` they need between about the same time and less than a tenth of the time of VB6 native code, see [doc/BENCHMARKS.md](doc/BENCHMARKS.md).

## Working on VeryBasic

Building it needs Windows, Visual Basic 6.0, PowerShell and a C compiler, which is Visual Studio, GCC or TCC. `build\build.cmd -NoTest` puts the result in `bin`: `veb.exe`, `veb-ide.exe`, `veb-x64.exe`, which runs and debugs programs of 64 bits, and the folder `Runtime` with what `veb build` makes programs from. The IDE is a native program, optimized in a release.

`build\build.cmd` without options also runs the short tests, on a separate desktop so that their windows do not get in the way, and with `-AllTests` all of them. `build\make-release.ps1` does this too and makes the ZIP of a release, whose version is set with `build\set-version.ps1`.

- [PLAN.md](PLAN.md) - the language, the design and what comes next
- [PROJECT-MAP.md](PROJECT-MAP.md) - where things are in the source
- [AGENTS.md](AGENTS.md) - coding style
- [doc/LIBRARY.md](doc/LIBRARY.md) - built-in functions and constants
- [doc/OPCODES.md](doc/OPCODES.md) - bytecode
- [doc/DEBUG-PROTOCOL.md](doc/DEBUG-PROTOCOL.md) - messages between the debugger and the program

## License

[MIT](LICENSE)

`veb-tcc-x86.dll` and `veb-tcc-x64.dll` contain [TinyCC](third_party/README.md), which has the license LGPL 2.1. They come with `veb-tcc-license.txt`, its source is in `third_party/tinycc`. Built programs contain nothing of it.

The icons of the IDE are from [Fugue Icons](third_party/README.md) by Yusuke Kamiyamane, licensed under a [Creative Commons Attribution 3.0 License](https://creativecommons.org/licenses/by/3.0/).
