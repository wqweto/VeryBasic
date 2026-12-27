# Debug protocol

Version 1. The debugger (`src/Core/cDebugSession.cls`) and the host that runs the program (`src/Core/mdDebugHost.bas`) are two processes of `veb.exe`. The messages are defined in `src/Core/mdMessage.bas`.

The debugger has the source text, the compiler and all names. The host knows only procedures by number, statements by number and variables by slot, so nothing in this protocol refers to lines or names.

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
| 3 | | Not used |

## Messages

A message is a Long with the size of what follows, then a Long with the number of the message, then its fields. The byte order is little-endian.

| Field | Format |
|---|---|
| Long | 4 bytes |
| Text | Long with the number of characters, then UTF-16 characters |
| List of X | Long with the number of items, then the items |
| Value | Long with the `VarType`, then 4 bytes for Single, 8 bytes for Double, Currency and Date, or a Text for String |

The debugger sends one command at a time. The host answers every command except **SetBreakpoints** and **Quit**.

### From the debugger

| Number | Message | Fields | Answer |
|---|---|---|---|
| 1 | Patch | See below | Stopped |
| 2 | Start | Procedure. It stops at the first statement | Stopped, Ended |
| 3 | Resume | Mode: 0 run, 1 step into, 2 step over, 3 step out | Stopped, Ended |
| 4 | SetBreakpoints | List of (procedure, statement). Replaces all earlier ones | |
| 5 | SetStatement | Statement of the current call that runs next | Stopped |
| 6 | GetLocals | Depth of the call, 0 for the current one | Values, one for each slot |
| 7 | GetGlobals | | Values, one for each module variable |
| 8 | Evaluate | Depth of the call, procedure number, Procedure, List of slots | Evaluated |
| 9 | Quit | | |

### From the host

| Number | Message | Fields |
|---|---|---|
| 101 | Hello | Protocol version, bytecode format |
| 102 | Stopped | Reason, error number, error text as Text, number of all calls, List of (procedure, position in its code). The list starts with the current call and has at most 200 items |
| 103 | Ended | Exit code |
| 104 | Values | List of Text |
| 105 | Evaluated | Reason, error number, error text as Text, result as Text. The reason is 1 if it succeeded |

Reasons: 0 none, the program did not run, 1 ended, 2 run-time error, 3 the procedure has compile errors, 4 breakpoint, 5 step, 6 pause.

After a run-time error the call is back at the start of the failing statement, so **Resume** runs it again.

## Procedure

| Field | Format |
|---|---|
| Code | List of Long, see `OPCODES.md` |
| Statements | List of (position in the code, statement to skip to). Statements are numbered from 1. The second number is 0, except for the first statement of an `Else` or `Case` branch, where it is the statement after the whole block |
| Constants | List of Value |
| Locals | List of (type, 1 if it holds a reference). Parameters come first |
| Parameters | Long, how many of the locals are parameters |
| Result | Long, slot of the result or -1 |
| Stack | Long, largest number of values on the stack |

## Patch

Brings in the program at the start and every edit after that. All parts are applied together while the program is stopped, in this order:

1. **New module variables:** List of (type, number of an old variable or -1). They get the next free numbers. The value of the old one is converted; if that is not possible the new one stays empty.
2. **Versions to keep:** List of (procedure, new number). Its running calls now belong to the new number.
3. **New code:** List of (number, Procedure).
4. **Replaced versions:** List of (old number, new number, List of statements, List of slots).
5. **Procedures with compile errors:** List of numbers. The program stops at their next statement.

Breakpoints are removed by a patch and have to be sent again.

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

The debugger compiles the text as a procedure with one `ByRef` parameter for each variable of the call. The list has the slot for each parameter, so assignments change the variables themselves. The result of an expression is always text. Breakpoints are ignored while it runs.
