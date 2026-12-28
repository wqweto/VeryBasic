# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after milestone N4b of phase 3. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with TCC, which comes with `veb` and is used by `--native`, and with Visual Studio 2026, by `--cc vs`. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

| Program | What it does | veb, ms | veb native, ms | the same with Visual Studio, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code | veb native / P-code |
|---|---|---|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 309 | 3 | 6 | 99 | 67 | 3.1 | 0.03 |
| `arrays` | Table of prime numbers in a `Byte` array | 179 | 17 | 4 | 25 | 7 | 7.2 | 0.68 |
| `calls` | Recursive function | 329 | 14 | 13 | 119 | 7 | 2.8 | 0.12 |
| `collections` | `Collection` with keys and `For Each` | 482 | 245 | 238 | 249 | 238 | 1.9 | 0.98 |
| `declares` | A `Declare` function | 992 | 8 | 7 | 8 | 5 | 124.0 | 1.00 |
| `double` | `Double` arithmetic | 296 | 39 | 9 | 118 | 86 | 2.5 | 0.33 |
| `events` | An event of a class with one handler | 140 | 50 | 49 | 75 | 44 | 1.9 | 0.67 |
| `late` | Methods of a class through `As Object` | 138 | 86 | 77 | 118 | 116 | 1.2 | 0.73 |
| `loop` | `Long` arithmetic in a loop | 418 | 30 | 12 | 80 | 9 | 5.2 | 0.38 |
| `objects` | Methods and properties of a class | 159 | 8 | 3 | 70 | 17 | 2.3 | 0.11 |
| `records` | Fields of UDTs in an array | 76 | 7 | 2 | 18 | 9 | 4.2 | 0.39 |
| `string` | Short strings | 495 | 87 | 94 | 181 | 155 | 2.7 | 0.48 |
| `variants` | Arithmetic with `Variant` | 1059 | 120 | 41 | 92 | 90 | 11.5 | 1.30 |

In the VM the difference is small where the work is done by library functions. It is largest where each instruction does little: tight loops, array elements, `Variant` arithmetic, and calls of small functions of Windows.

Native code is at least as fast as P-code in every program but `variants`, which needs Visual Studio for that. TCC does not optimize and does not put the small functions of the C code in their callers, so an optimizing compiler gains most where there are many of them: `variants`, `double`, `arrays` and `loop`. Nothing is gained by `collections`, where all time is spent in the `Collection` of the VB6 runtime, and less than elsewhere by `late` and `events`, where the VM finds the methods.
