# Debug protocol

Version 10. The debugger (`src/Core/cDebugSession.cls`) and the host that runs the program (`src/Core/mdDebugHost.bas`) are two processes of `veb.exe`. The messages are defined in `src/Core/mdMessage.bas`.

The debugger has the source text, the compiler and all names. The host knows procedures and types by number, statements by number and variables by slot, so nothing in this protocol refers to lines. The names of members and parameters are there for calls that are found while the program runs, and to show values.

## Connection

1. The debugger picks a name that starts with `VeryBasic-` and contains its process id. It creates the pipe `\\.\pipe\<name>` and a shared memory block `<name>` with room for one Long.
2. It starts `veb.exe host <name>`. The host opens both and sends **Hello**.
3. If the protocol version or the bytecode format of the host is different, the debugger does not go on.
4. The host ends on **Quit**, or when the pipe is closed. The debugger puts the host in a job object, so that it also ends when the debugger is killed.

### Shared memory

The host looks at this Long before every statement, and only a value other than 0 makes it do more.

| Byte | Written by | Meaning |
|---|---|---|
| 0 | Debugger | Pause as soon as possible. The program stops at its next statement |
| 1 | Host | A step is in progress |
| 2 | Host | A running call may have to move to a new version of its procedure |
| 3 | Host | Variables are watched |

## Messages

A message is a Long with the size of what follows, then a Long with the number of the message, then its fields. The byte order is little-endian.

| Field | Format |
|---|---|
| Long | 4 bytes |
| Text | Long with the number of characters, then UTF-16 characters |
| List of X | Long with the number of items, then the items |
| Value | Long with the `VarType`, then 4 bytes for Single, 8 bytes for Double, Currency and Date, or a Text for String. For an array the lower bound and the number of elements follow, then the bytes of a Byte array, or a Value for each element |

The debugger sends one command at a time. The host answers every command except **SetBreakpoints**, **SetIgnored** and **Quit**.

### From the debugger

| Number | Message | Fields | Answer |
|---|---|---|---|
| 1 | Patch | See below | Stopped |
| 2 | Start | Procedure, title of the program as Text. It stops at the first statement | Stopped, Ended |
| 3 | Resume | Mode: 0 run, 1 step into, 2 step over, 3 step out, 4 go on to the handler of the error and stop at its first statement | Stopped, Ended |
| 4 | SetBreakpoints | News, List of (procedure, statement, id, hits, condition as Evaluator, log as Evaluator). Replaces all earlier ones | |
| 5 | SetStatement | Depth of the call, 0 for the current one, statement of the last version of its procedure that runs next. The calls that it has made end. Nothing changes if code outside of the program has called one of them | Stopped |
| 6 | GetLocals | Depth of the call, 0 for the current one | Values, one for each slot |
| 7 | GetGlobals | | Values, one for each module variable |
| 8 | Evaluate | Depth of the call, procedure number, News, Procedure, List of slots, type, 1 if it may stop | Evaluated, Ended, Stopped |
| 9 | Quit | | |
| 10 | SetWatches | News, List of (id, call, type of the variable, address as Evaluator, value as Evaluator). Replaces all earlier ones | Values, two for each watch |
| 11 | SetIgnored | 1 to ignore every error that is handled, List of error numbers | |
| 12 | GetVariables | Depth of the call, or -1 for the module variables | Items, one for each slot or module variable |
| 13 | ListItems | Type, address and in place of an item, number of the first one inside it. -1 stands for the item itself | Items, at most 100 |
| 14 | GetStop | | Stopped, with the reason 0 and the calls as they are now |

### From the host

| Number | Message | Fields |
|---|---|---|
| 101 | Hello | Protocol version, bytecode format |
| 102 | Stopped | Reason, error number, error text as Text, 1 if the program handles the error, number of all calls, List of (procedure, position in its code), List of changes, number of lost values. The list of calls starts with the current one and has at most 200 items |
| 103 | Ended | Exit code |
| 104 | Values | List of Text |
| 105 | Evaluated | Reason, error number, error text as Text, result as Text. The reason is 1 if it succeeded |
| 106 | Printed | Text that `Debug.Print` writes. It can come before any answer. The debugger sends an empty **Printed** back when it has shown the text, and the program waits for that |
| 107 | Items | Number of all items, List of (name as Text, type as Text, value as Text, 1 if there is something inside, type, address, 1 if in place). In place is an array inside a UDT, the address is that of its data |

Reasons: 0 none, the program did not run, 1 ended, 2 run-time error, 3 the procedure has compile errors, 4 breakpoint, 5 step, 6 pause, 7 a watched variable has changed.

After a run-time error the call is back at the start of the failing statement, so **Resume** runs it again. The program stops before any `On Error` of it sees the error, unless the error is ignored. An error that nothing handles always stops it.

**Changes** has an item for each watched variable that is different since the last stop: id, 1 if the variable is gone, old value as Text, new value as Text, and procedure and position of the statement that did it. **Lost values** is the number of values that a patch could not convert to their new type. They are empty now.

**News** is what the program does not have yet and the rest of the message can use: List of (type number, Type), List of (procedure number, Procedure). The second list has the methods of interfaces without `IDispatch` that are used for the first time in an expression of the debugger, otherwise it is empty.

### Stops in calls from outside

A member of a class can be called by code outside the program, such as a COM object, while an instruction of the program runs. When the program stops in such a call, the host answers **Stopped** as usual and handles commands from there. Everything works as in an ordinary stop. Execution of the outer procedures goes on only after the call has returned to the outside code. If the program ends there, the host process ends without returning to it.

## Breakpoints and watches

An **Evaluator** is code that the debugger compiled for a place in the program: procedure number or 0 if there is none, 1 if its Procedure follows, the Procedure, List of slots as for **Evaluate**. Its Procedure is sent only the first time.

A breakpoint with a condition stops when the result is not `False` or 0. It also stops when the condition itself fails, with that error. **Hits** is the number of the first time it stops, counted after the condition; the host counts them by id, so they go on after a patch. A breakpoint with a log prints the text and does not stop.

A watch is for a variable of a running call, or for a module variable when call is 0. The host compares the memory at its address before every statement. The address itself is found again when something in the path to it has changed, such as the object in `oItem.Next.Value`. When a type has no memory to compare, the result of the value code is compared as text. For each watch **Values** has an error, or an empty Text and the current value.

## Procedure
| Field | Format |
|---|---|
| Code | List of Long, see `OPCODES.md` |
| Statements | List of (position in the code, statement to skip to). Statements are numbered from 1. The second number is 0, except for the first statement of an `Else` or `Case` branch, where it is the statement after the whole block |
| Constants | List of Value |
| Locals | List of (name as Text, type, flags, role, statement, Value). Parameters come first. Flags: 1 it holds a reference, 2 the parameter is optional and Value is its default. Role is 0 for ordinary variables; the others are values that a statement or a block keeps, see `LNG_ROLE_` in `src/Core/mdProgram.bas` |
| Parameters | Long, how many of the locals are parameters |
| Result | Long, slot of the result or -1 |
| Stack | Long, largest number of values on the stack |
| CDecl | Long, 1 when outside code calls it by the C convention |
| Library | Long, 1 for a procedure of the standard library. Its errors belong to the statement that calls it |

## Type

Types of the program are numbered from 64, smaller numbers are the built-in ones of `UcsDataTypeEnum`. A number is never reused.

| Field | Format |
|---|---|
| Kind | Long, see `UcsTypeKindEnum` |
| Name | Text |
| Size, alignment | Two Longs, in bytes |
| Owned | 1 if values of the type hold strings, objects or arrays |
| Element type, length | Two Longs, for arrays, `WithEvents` variables and fixed-length strings |
| Bounds | List of (lower bound, upper bound), empty for a dynamic array |
| Fields | List of (name as Text, type, offset, level, source, 1 if public). A deleted field of a class has no name |
| Methods | List of (name as Text, kind, procedure, target, flags). Flags: 1 public, 2 default member, 4 enumerator. In the type of a `WithEvents` variable these are the procedures for its events, target is the procedure number of the event or its number in a type library |
| Interfaces | List of the types that a class implements. Target of its methods is the procedure they stand for |
| `Class_Initialize`, `Class_Terminate` | Two procedure numbers or 0 |
| Class id, interface id | Two Texts, GUIDs of a type from a type library or empty |
| Direct | Long, 1 for an interface without `IDispatch` |

**Fields of a class** keep their place while the program runs. A new field goes to an extra block of memory that existing objects get, one block for each edit; level is the number of the block and 0 stands for the object itself. A field with a new type is a new field too, and source is the number of the field whose value it takes over.

**A UDT with other fields** is a new type. Every variable that uses it is converted: fields are matched by name and array elements by index.

## Patch

Brings in the program at the start and every edit after that. All parts are applied together while the program is stopped, in this order:

1. **Resource file:** Text, the full path of the file in `App.ResFile`, or empty.
2. **New and changed types:** News.
3. **New module variables:** List of (type, number of an old variable or -1). They get the next free numbers. The value of the old one is converted; if that is not possible the new one stays empty.
4. **Versions to keep:** List of (procedure, new number). Its running calls now belong to the new number.
5. **New code:** List of (number, Procedure).
6. **Replaced versions:** List of (old number, new number, List of statements, List of slots).
7. **Procedures with compile errors:** List of numbers. The program stops at their next statement.

References to a variable that was converted are led to its new place, in all running calls. Breakpoints are removed by a patch and have to be sent again.

### Replaced versions

A procedure number is never reused for something else, so calls that are already running keep valid code. When a procedure changes and its parameters and result do not, the old code moves to a new number and the new code takes the old one, so that callers need no change. Otherwise the new code gets a new number.

For each old statement the list of statements has the new statement where it continues. For each slot of the new version the list of slots has:

| Value | Meaning |
|---|---|
| 0 or more | The old slot with the value, converted if the type is different |
| -1 | Empty |
| -2 - N | A reference to slot N of the same call |

The current call moves to the new version at once. Each of the others moves when it is on top again and reaches its next statement.

## Evaluate

The debugger compiles the text as a procedure with one `ByRef` parameter for each variable of the call. The list has the slot for each parameter, so assignments change the variables themselves. In a class it is a method, so that `Me` and private members can be used. The result of an expression is always text. A UDT or an array has no text of its own, so for them the code returns the address of the variable and **type** is its type; otherwise it is -1. The answer is **Ended** if the text ends the program.

Breakpoints are ignored while it runs, unless it may stop. Then a breakpoint, a pause or compile errors in a procedure that it has called give the answer **Stopped**, and the program is debugged as usual, also with other **Evaluate** commands. The list of calls has the procedures that the text has called, then the procedure number of the text itself, then the calls of the program below it. The one right below waits before the statement at its position. **Evaluated** is the answer to the **Resume** after which the text comes to its end. After it the program is where it was before, and **GetStop** gives its calls, because edits can have changed them.
