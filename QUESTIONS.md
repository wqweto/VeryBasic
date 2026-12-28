# Open questions

Work goes on with the answer under **Now**. Write yours after **Answer**, a question that is settled moves to `PLAN.md`.

## 1. Is `GoSub` still left out

Of 1000 projects from Planet Source Code 20 use `GoSub`, and for about 12 it is the only thing that keeps them from compiling. It was agreed to leave it out.

**Now:** still left out. It can be added cheaply: `Return` needs a slot with the statement to go back to, and native code handles it like `Resume`. I would add it for old code and let `veb check` warn.

**Answer:**

## 2. MDI forms

13 of the 1000 projects have an MDI form.

**Now:** not supported. The IDE does not need them, and new programs rarely use them. I would leave them out until somebody asks.

**Answer:**

## 3. Protocol between the IDE and the compiler

The IDE is an ordinary program that starts `veb serve` and talks to it through a pipe, in lines of text. The plan had native objects inside `veb.exe`, but the compiler and the VM share the tables of the current program, so both cannot be used in one process.

**Now:** two processes, see "Phase 2" in `PLAN.md`.

**Answer:**

## 4. Form designer

The IDE of phase 2 has no visual form designer. Imported and new forms are changed in their designer file.

**Now:** its own plan after the IDE works and native code covers the language.

**Answer:**

## 5. Which runtime goes into built programs

`bin\own` has stubs made by VeryBasic from its own source, which do not use `msvbvm60.dll`. They pass the same tests as the ones that VB6 compiles. Native programs are as fast with both, bytecode is sometimes faster and sometimes up to twice slower.

**Now:** the stubs of VB6 remain the default, because `msvbvm60.dll` is a part of every Windows. I would change this when an x64 runtime exists, which cannot use that DLL.

**Answer:**
