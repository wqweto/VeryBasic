# Bytecode instructions

Generated from `build/opcodes.txt`, do not edit.

Bytecode format: 1. Instructions: 205.

Code is a sequence of 32-bit numbers. An instruction is one number, followed by one more if it has an operand.
For an instruction with several types, the code is the base code plus the number of the type, and the type is added to the name, as in `AddLong`.

| Operand | Meaning |
|---|---|
| value | The value itself |
| const | Index in the constant table |
| slot | Local variable or parameter |
| global | Module variable |
| target | Position in the code of the procedure |
| proc | Index in the procedure table |
| builtin | Number of a built-in function |
| type | Number of a type |

In the stack columns `T` is the type of the instruction, `S` the type given by the operand, `Ref` the address of a variable, and `*` depends on the called procedure. The last one listed is on top of the stack.

## Types

| Number | Type |
|---|---|
| 0 | Bool |
| 1 | Byte |
| 2 | Int |
| 3 | Long |
| 4 | Ptr |
| 5 | Sng |
| 6 | Dbl |
| 7 | Cur |
| 8 | Date |
| 9 | Str |
| 10 | Obj |
| 11 | Var |

## Flow

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 000 | Nop |  |  |  |  | Does nothing |
| 001 | Stmt |  |  |  |  | Starts a statement; the stack is empty here |
| 002 | Jump |  | target |  |  | Continues at the target |
| 003 | JumpIf |  | target | Bool |  | Continues at the target if True |
| 004 | JumpIfNot |  | target | Bool |  | Continues at the target if False |
| 005 | Call |  | proc | `*` | `*` | Calls a procedure through the procedure table |
| 006 | CallBuiltin |  | builtin | `*` | `*` | Calls a built-in function |
| 007 | Ret |  |  |  |  | Returns to the caller |
| 00C | End |  |  |  |  | Ends the program |

## Addresses

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 008 | PushLocalRef |  | slot |  | Ref | Address of a local variable |
| 009 | PushGlobalRef |  | global |  | Ref | Address of a module variable |
| 00A | PushParamRef |  | slot |  | Ref | Address held by a ByRef parameter |

## Constants and stack

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 010 | Push | Bool Byte Int Long | value |  | T | Pushes the operand itself |
| 010 | Push | Sng Dbl Cur Date Str | const |  | T | Pushes an entry of the constant table |
| 020 | Pop | Bool Byte Int Long Sng Dbl Cur Date Str |  | T |  | Discards the top of the stack |

## Variables

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 030 | LoadLocal | Bool Byte Int Long Sng Dbl Cur Date Str | slot |  | T | Reads a local variable or ByVal parameter |
| 040 | StoreLocal | Bool Byte Int Long Sng Dbl Cur Date Str | slot | T |  | Writes a local variable or ByVal parameter |
| 050 | LoadGlobal | Bool Byte Int Long Sng Dbl Cur Date Str | global |  | T | Reads a module variable |
| 060 | StoreGlobal | Bool Byte Int Long Sng Dbl Cur Date Str | global | T |  | Writes a module variable |
| 070 | LoadRef | Bool Byte Int Long Sng Dbl Cur Date Str | slot |  | T | Reads the variable a ByRef parameter refers to |
| 080 | StoreRef | Bool Byte Int Long Sng Dbl Cur Date Str | slot | T |  | Writes the variable a ByRef parameter refers to |

## Arithmetic

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 090 | Add | Byte Int Long Sng Dbl Cur |  | T,T | T | Addition; error 6 on overflow |
| 0A0 | Sub | Byte Int Long Sng Dbl Cur |  | T,T | T | Subtraction; error 6 on overflow |
| 0B0 | Mul | Byte Int Long Sng Dbl Cur |  | T,T | T | Multiplication; error 6 on overflow |
| 0C0 | Div | Sng Dbl |  | T,T | T | Division; error 11 when dividing by zero |
| 0D0 | IDiv | Byte Int Long |  | T,T | T | Integer division; error 11 when dividing by zero |
| 0E0 | Mod | Byte Int Long |  | T,T | T | Remainder; error 11 when dividing by zero |
| 0F0 | Pow | Sng Dbl |  | T,T | T | Power |
| 100 | Neg | Int Long Sng Dbl Cur |  | T | T | Changes the sign; error 6 on overflow |

## Logic

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 110 | Not | Bool Byte Int Long |  | T | T | Bitwise Not |
| 120 | And | Bool Byte Int Long |  | T,T | T | Bitwise And |
| 130 | Or | Bool Byte Int Long |  | T,T | T | Bitwise Or |
| 140 | Xor | Bool Byte Int Long |  | T,T | T | Bitwise Xor |
| 150 | Eqv | Bool Byte Int Long |  | T,T | T | Bitwise Eqv |
| 160 | Imp | Bool Byte Int Long |  | T,T | T | Bitwise Imp |

## Comparison

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 170 | Eq | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Equal |
| 180 | Ne | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Not equal |
| 190 | Lt | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Less than |
| 1A0 | Le | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Less than or equal |
| 1B0 | Gt | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Greater than |
| 1C0 | Ge | Bool Byte Int Long Sng Dbl Cur Date Str |  | T,T | Bool | Greater than or equal |

## Strings and conversion

| Code | Name | Types | Operand | Pops | Pushes | Description |
|---|---|---|---|---|---|---|
| 00B | Concat |  |  | Str,Str | Str | Joins two strings |
| 1D0 | Conv | Bool Byte Int Long Sng Dbl Cur Date Str | type | S | T | Converts from the operand type; error 6 or 13 on failure |
