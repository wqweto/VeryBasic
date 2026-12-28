# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after milestone N3 of phase 3. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with Visual Studio 2026. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

| Program | What it does | veb, ms | veb native, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code | veb native / P-code |
|---|---|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 276 | 8 | 59 | 61 | 4.7 | 0.14 |
| `arrays` | Table of prime numbers in a `Byte` array | 165 | 0 | 26 | 7 | 6.3 | 0.00 |
| `calls` | Recursive function | 302 | 0 | 119 | 5 | 2.5 | 0.00 |
| `collections` | `Collection` with keys and `For Each` | 456 | 223 | 243 | 235 | 1.9 | 0.92 |
| `declares` | A `Declare` function | 927 | 8 | 10 | 4 | 95.8 | 0.80 |
| `double` | `Double` arithmetic | 281 | 3 | 121 | 88 | 2.3 | 0.03 |
| `events` | An event of a class with one handler | 125 | 44 | 68 | 48 | 1.8 | 0.64 |
| `late` | Methods of a class through `As Object` | 122 | 73 | 114 | 108 | 1.1 | 0.64 |
| `loop` | `Long` arithmetic in a loop | 397 | 17 | 82 | 10 | 4.9 | 0.21 |
| `objects` | Methods and properties of a class | 154 | 2 | 71 | 16 | 2.2 | 0.03 |
| `records` | Fields of UDTs in an array | 61 | 0 | 16 | 12 | 3.7 | 0.00 |
| `string` | Short strings | 462 | 96 | 174 | 148 | 2.6 | 0.55 |
| `variants` | Arithmetic with `Variant` | 1069 | 39 | 93 | 89 | 11.5 | 0.42 |

In the VM the difference is small where the work is done by library functions. It is largest where each instruction does little: tight loops, array elements, `Variant` arithmetic, and calls of small functions of Windows.

Native code is at least as fast as P-code in every program. Nothing is gained by `collections`, where all time is spent in the `Collection` of the VB6 runtime, and less than elsewhere by `late` and `events`, where the VM finds the methods.
