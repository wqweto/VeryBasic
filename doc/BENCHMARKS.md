# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after phase 4. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with TCC, which comes with `veb` and is used by `--native`, and with Clang 18, by `--optimize`. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

| Program | What it does | veb, ms | veb native, ms | veb optimized, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code | veb native / P-code |
|---|---|---|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 300 | 8 | 2 | 60 | 58 | 5.0 | 0.13 |
| `arrays` | Table of prime numbers in a `Byte` array | 171 | 10 | 2 | 23 | 6 | 7.4 | 0.43 |
| `calls` | Recursive function | 303 | 13 | 3 | 118 | 4 | 2.6 | 0.11 |
| `collections` | `Collection` with keys and `For Each` | 468 | 42 | 29 | 231 | 225 | 2.0 | 0.18 |
| `declares` | A `Declare` function | 955 | 7 | 4 | 10 | 6 | 95.5 | 0.70 |
| `double` | `Double` arithmetic | 277 | 35 | 6 | 112 | 82 | 2.5 | 0.31 |
| `errors` | A handler in each call, 50,000 errors | 1458 | 94 | 38 | 814 | 397 | 1.8 | 0.12 |
| `events` | An event of a class with one handler | 124 | 15 | 5 | 70 | 46 | 1.8 | 0.21 |
| `late` | Methods of a class through `As Object` | 145 | 24 | 10 | 116 | 108 | 1.3 | 0.21 |
| `loop` | `Long` arithmetic in a loop | 381 | 29 | 9 | 78 | 8 | 4.9 | 0.37 |
| `matrix` | Arrays of `Double` as parameters | 700 | 105 | 20 | 182 | 122 | 3.8 | 0.58 |
| `objects` | Methods and properties of a class | 151 | 6 | 4 | 65 | 17 | 2.3 | 0.09 |
| `records` | Fields of UDTs in an array | 68 | 4 | 0 | 14 | 5 | 4.9 | 0.29 |
| `string` | Short strings | 452 | 75 | 45 | 169 | 147 | 2.7 | 0.44 |
| `sum` | A loop over an array with fixed bounds | 3160 | 235 | 42 | 615 | 60 | 5.1 | 0.38 |
| `variants` | Arithmetic with `Variant` | 1140 | 91 | 31 | 90 | 86 | 12.7 | 1.01 |

In the VM the difference is small where the work is done by library functions. It is largest where each instruction does little: tight loops, array elements, `Variant` arithmetic, and calls of small functions of Windows.

Many of the programs are too short to tell optimized code from that of VB6. This is the same with more rounds, x86, in ms with the start of the program subtracted:

| | Clang | Visual Studio | VB6 native |
|---|---|---|---|
| `loop`, 200 million rounds | 159 | 230 | 159 |
| `calls`, Fibonacci of 38 | 124 | 149 | 109 |
| `double`, 60 million rounds | 65 | 93 | 966 |
| `records`, 20 million fields | 21 | 29 | 201 |
| `arrays`, 60 tables | 205 | 266 | 316 |
| `objects`, 40 million rounds | 55 | 75 | 1321 |
| `variants`, 15 million rounds | 173 | 139 | 496 |
| `string`, 4 million texts | 184 | 284 | 565 |
| `sum`, 200 million elements | 75 | 76 | 110 |
| `matrix`, 100 products | 193 | 210 | 1125 |
| `errors`, 10 million calls | 64 | 66 | 795 |
| `collections`, 6 million items | 75 | 78 | 319 |
| `events`, 6 million events | 78 | 71 | 843 |
| `late`, 4 million calls | 224 | 216 | 2100 |

Clang gets `-Os`, because it makes a third less code and is nearly always as fast as `-O2`, which `--cc-options -O2` chooses. It is slower in `calls`, which needs 107 ms with `-O2`, the same as VB6, in `sum`, 42 ms, and a little in `late`. `loop` and `calls` are the only ones where VB6 is as fast, because there both do the same work: arithmetic with a check for overflow, and calls with a check of the stack. The programs of VB6 have all checks too.

Sizes of built files for x86, in KB. Those with bytecode are the stub and the program, and need `msvbvm60.dll`. Native ones need only DLL files of Windows.

| | bytecode | `--native` | `--optimize` |
|---|---|---|---|
| `calls` | 312 | 198 | 56 |
| `string` | 312 | 200 | 56 |
| `veb-ide.exe` | 1052 | 4756 | 3312 |
