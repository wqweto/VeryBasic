# Service protocol

`veb serve <file>` is the compiler and the debugger for the IDE. The IDE (`src/Ide`) starts it, writes commands to its input and reads answers and events from its output. The source is `src/Cli/cService.cls`, tests are in `test/service`.

## Lines

- A message is one line of UTF-8 text with fields separated by tabs. In a field `\t`, `\r`, `\n` and `\\` stand for a tab, the two characters of a line break and a backslash.
- A command is a number chosen by the IDE, the name of the command and its fields. Fields at the end that are empty can be left out.
- The answer is the same number, then `ok` and the result, or `error` and a text.
- An event has the number 0, its name and its fields. It can come between a command and its answer.
- A list is the number of its items, then the fields of each one.
- Files have the names that the IDE uses, and imported ones are relative to the file that imports them. Those of the library start with `std\`.

After `window` the service posts `WM_APP` to that window whenever there is something to read.

While the program runs, `pause`, `end`, `quit` and the commands about names (`complete`, `describe`, `parameters`, `uses`, `format`, `locate`) or about type libraries are handled at once. `text`, `close`, `breaks`, `stopat` and `ignore` stop it for a moment without an event. All other commands wait until it stops.

## Commands

| Command | Fields | Result |
|---|---|---|
| `window` | Handle of a window | |
| `open` | File where the program starts | As for `check` |
| `text` | File, text of an open file as it is in the editor. A program that is stopped goes on with it | As for `check` |
| `close` | File, its text is read from the disk again | |
| `check` | | List of (`error` or `warning`, file, line, column, text) |
| `files` | | List of files, those imported too |
| `read` | File, also one of the library; `disk` for the file itself when it has another text in the editor | Its text |
| `save` | File, text | |
| `outline` | File | List of (level, kind, name, line, last line). Kinds are `class`, `type`, `enum`, `procedure`, `get`, `let` and `set`. Members of a class have level 1 |
| `complete` | Place | Column where the unfinished word starts, list of (kind, name) with all names that fit there, sorted. Kinds are `variable`, `constant`, `procedure`, `property`, `event`, `class`, `type`, `enum`, `module` and `keyword` |
| `describe` | Place of a name | Its declaration as text, then file, line, column and size of the name in it. There is no file for names that are built in, and nothing at all for unknown ones |
| `parameters` | Place in the arguments of a call | Number of the argument from 0, then as for `describe` for the procedure |
| `locate` | Place of a name | For a name of a type library its type with the name of the library in front, as in `ADODB.Connection`, and its member. Both are empty for other names |
| `libraries` | | List of items, one for each type library that the program imports |
| `types` | Library | List of items: the types of the library, sorted by name |
| `members` | Library, type | List of items: the members of the type, sorted by name |
| `search` | Library or nothing for all, text, library, type and member where the search starts | Library, type and member of the next name with the text, nothing after the last one |
| `uses` | Place of a name | Its declaration as text, list of (file, line, column, size). The declaration comes first |
| `format` | File, first line, last line, text of the file | List of (file, line, text) with the lines that change: the statements on these lines as VB6 writes them. A statement with an error stays as it is. The names get the case of their declarations, and when a declaration on these lines has a new case, it goes to the lines that use it, also in other files whose text the service has |
| `start` | Arguments for the program, `inline` if it shares the console of the service | Event `stopped` at the first statement. There are no breakpoints yet |
| `go` | 0 run, 1 step into, 2 step over, 3 step out; file and line where it stops once | Events `running`, then `stopped` or `ended` |
| `handler` | | Goes on in the error handler of the program and stops there |
| `pause` | | Event `stopped` when the program reaches its next statement |
| `end` | | Event `ended` |
| `next` | File, line that runs next, number of the call that comes first when several have this line. It can be in every procedure of the call stack, the calls that it has made end | Event `stopped` |
| `breaks` | File, list of (line, hits, condition, log), which are all breakpoints of the file | List of lines without a statement |
| `stack` | | List of (procedure, file, line), the current one first |
| `locals` | Depth of the call, 0 for the current one | Variables |
| `globals` | | Variables of the modules |
| `watch` | Depth, expression, optionally the file and the line where it is. A name that starts with a dot is that of the With where the call is, on a line of another With it is an error | One variable |
| `items` | Number of a variable, how many items to leave out at the start | Variables inside it, at most 100 |
| `eval` | Depth, expression | Its value as text |
| `exec` | Depth, statement | |
| `immediate` | Depth, line of the Immediate pane, a value after `?` or `Print`, otherwise a statement | Its value as text and 1, or an empty text and 0 |
| `stopat` | Depth, variable, anything to remove it | The program stops when the variable changes. Its value now |
| `ignore` | Error number or `all`, for `all` also `on` or `off` | Turns it on and off for errors that the program handles, or sets it |
| `large` | | For tests: the program counts as a large one, see below |
| `quit` | | The service ends together with the program |

**Variables** are the number of all of them and a list of (name, type, value, number). The number is for `items`, 0 if there is nothing inside. It is valid until the program goes on or its text changes.

**Items** of type libraries are a kind, a name, the declaration, the help text of the library and 1 for a hidden one. Kinds are `library`, `class`, `interface`, `enum`, `type`, `module`, `alias`, and for members `procedure`, `property`, `event`, `constant` and `field`.

A **place** is a file, a line, a column and optionally the text of the file, if it is not the one that `text` has sent. The names are found by the compiler, so a statement with an error, or an error somewhere else in the file, does not matter.

The procedures that `immediate` calls stop at breakpoints and after `pause`. Then the event is `stopped` as usual, with `[Immediate]` and the line 0 among the calls, between them and the program below. All commands can be used, also another `immediate`. When the line comes to its end, the event `stopped` gives the place where the program was before, and after it comes the answer to `immediate`. The other commands with expressions never stop.

For the names in a line of the Immediate pane the file is empty, the line is the depth of the call and the text is only this line. It can start with `?` or `Print`. Without a program that is debugged the names are those of the file where it starts.

After `open`, `text` or `check` the compiled program stays in memory. A change inside of procedures compiles only them, for the names, for the errors and for a program that is debugged. `start` uses the program that is there, if nothing else has changed. When something else has changed and the program takes long to compile, the answer to `text` comes after some time without commands, at most 3 seconds and the time for compiling. Until then the names are those of the last program that was compiled.

## Events

| Event | Fields |
|---|---|
| `running` | |
| `stopped` | Reason: `breakpoint`, `step`, `pause`, `error`, `broken` for a procedure with compile errors, `change` for `stopat`; error number, error text, 1 if the program handles the error; stack as above; list of texts about variables that have changed |
| `ended` | Exit code |
| `lost` | The process of the program is gone |
| `printed` | Text from `Debug.Print` |
| `note` | What the user has to know about an edit |
| `progress` | What is done now, how much of it in percent or -1 when nobody knows, and the name of a file or nothing. Only after `window`, for work of more than 0.3 seconds, also before the answer to a command. At the end the first field is empty. `veb build --progress` writes the same lines |

## Example

```
> 1   start
< 1   ok
< 0   stopped   step   0      0   1   Main   C:\Work\main.veb   5   0
> 2   breaks   C:\Work\main.veb   1   9   0
< 2   ok   0
> 3   go   0
< 3   ok
< 0   running
< 0   stopped   breakpoint   0      0   2   AddUp   C:\Work\main.veb   9   Main   C:\Work\main.veb   6   0
> 4   locals   0
< 4   ok   1   1   lCount   Long   3   0
```
