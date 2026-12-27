# Project map

- plan, decisions and milestones - `PLAN.md`
- build everything and run the tests - `build\build.cmd` (`-NoTest` skips the tests), result in `bin`
- run the tests only - `test\run-tests.ps1` (`-Filter name*`), format of `.test` files at its top
- instruction set - `build/opcodes.txt`
- generated instruction files - `src/Core/mdOpcodes.bas` and `doc/OPCODES.md`, from `build/make-opcodes.ps1`
- veb commands and argument parsing - `src/Cli/mdMain.bas`, `pvRunCommand`
- console output and code pages - `src/Core/mdConsole.bas`
- `LongPtr` for VB6 - `src/Core/mdGlobals.bas`
