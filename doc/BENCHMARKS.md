# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after phase 4. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with TCC, which comes with `veb` and is used by `--native`, and with Clang 18, by `--optimize`. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

| Program | What it does | veb, ms | veb native, ms | veb optimized, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code | veb native / P-code |
|---|---|---|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 282 | 3 | 3 | 62 | 58 | 4.5 | 0.05 |
| `arrays` | Table of prime numbers in a `Byte` array | 172 | 9 | 2 | 22 | 5 | 7.8 | 0.41 |
| `calls` | Recursive function | 303 | 12 | 4 | 115 | 4 | 2.6 | 0.10 |
| `collections` | `Collection` with keys and `For Each` | 481 | 43 | 29 | 231 | 227 | 2.1 | 0.19 |
| `declares` | A `Declare` function | 975 | 6 | 3 | 10 | 4 | 97.5 | 0.60 |
| `double` | `Double` arithmetic | 287 | 35 | 6 | 116 | 82 | 2.5 | 0.30 |
| `errors` | A handler in each call, 50,000 errors | 1448 | 88 | 29 | 784 | 392 | 1.8 | 0.11 |
| `events` | An event of a class with one handler | 129 | 14 | 3 | 68 | 47 | 1.9 | 0.21 |
| `late` | Methods of a class through `As Object` | 145 | 25 | 11 | 116 | 106 | 1.3 | 0.22 |
| `loop` | `Long` arithmetic in a loop | 404 | 30 | 9 | 75 | 10 | 5.4 | 0.40 |
| `matrix` | Arrays of `Double` as parameters | 698 | 106 | 23 | 184 | 116 | 3.8 | 0.58 |
| `objects` | Methods and properties of a class | 150 | 4 | 1 | 66 | 19 | 2.3 | 0.06 |
| `records` | Fields of UDTs in an array | 66 | 2 | 0 | 14 | 5 | 4.7 | 0.14 |
| `string` | Short strings | 455 | 77 | 49 | 170 | 144 | 2.7 | 0.45 |
| `sum` | A loop over an array with fixed bounds | 3259 | 220 | 24 | 611 | 59 | 5.3 | 0.36 |
| `variants` | Arithmetic with `Variant` | 1144 | 89 | 30 | 93 | 87 | 12.3 | 0.96 |

In the VM the difference is small where the work is done by library functions. It is largest where each instruction does little: tight loops, array elements, `Variant` arithmetic, and calls of small functions of Windows.

Many of the programs are too short to tell optimized code from that of VB6. This is the same with more rounds, x86, in ms with the start of the program subtracted:

| | Clang | Visual Studio | VB6 native |
|---|---|---|---|
| `loop`, 200 million rounds | 160 | 213 | 158 |
| `calls`, Fibonacci of 38 | 107 | 123 | 107 |
| `double`, 60 million rounds | 64 | 90 | 948 |
| `records`, 20 million fields | 21 | 28 | 196 |
| `arrays`, 60 tables | 209 | 257 | 322 |
| `objects`, 40 million rounds | 56 | 74 | 1324 |
| `variants`, 15 million rounds | 168 | 136 | 495 |
| `string`, 4 million texts | 187 | 281 | 584 |
| `sum`, 200 million elements | 42 | 74 | 108 |
| `matrix`, 100 products | 201 | 214 | 1120 |
| `errors`, 10 million calls | 56 | 67 | 793 |
| `collections`, 6 million items | 69 | 76 | 316 |
| `events`, 6 million events | 63 | 69 | 850 |
| `late`, 4 million calls | 185 | 209 | 2109 |

Nothing is slower than VB6. `loop` and `calls` are the same, because there both do the same work: arithmetic with a check for overflow, and calls with a check of the stack. The programs of VB6 have all checks too.

Sizes of built files for x86, in KB. Those with bytecode are the stub and the program, and need `msvbvm60.dll`. Native ones need only DLL files of Windows.

| | bytecode | `--native` | `--optimize` |
|---|---|---|---|
| `calls` | 312 | 198 | 63 |
| `string` | 312 | 200 | 64 |
| `veb-ide.exe` | 1052 | 4644 | 3994 |
