# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after milestone N2 of phase 3. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with Visual Studio 2026. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

| Program | What it does | veb, ms | veb native, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code | veb native / P-code |
|---|---|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 372 | 0 | 58 | 57 | 6.4 | 0.00 |
| `arrays` | Table of prime numbers in a `Byte` array | 165 | 2 | 19 | 5 | 8.4 | 0.08 |
| `calls` | Recursive function | 311 | 6 | 112 | 4 | 2.8 | 0.05 |
| `collections` | `Collection` with keys and `For Each` | 141 | 65 | 71 | 68 | 2.0 | 0.92 |
| `double` | `Double` arithmetic | 283 | 8 | 114 | 83 | 2.5 | 0.07 |
| `late` | Methods of a class through `As Object` | 131 | 73 | 113 | 104 | 1.2 | 0.64 |
| `loop` | `Long` arithmetic in a loop | 387 | 9 | 72 | 8 | 5.4 | 0.13 |
| `objects` | Methods and properties of a class | 152 | 1 | 64 | 16 | 2.4 | 0.01 |
| `records` | Fields of UDTs in an array | 64 | 3 | 10 | 0 | 6.4 | 0.29 |
| `string` | Short strings | 497 | 91 | 173 | 140 | 2.9 | 0.53 |
| `variants` | Arithmetic with `Variant` | 1063 | 35 | 91 | 85 | 11.7 | 0.38 |

In the VM the difference is small where the work is done by library functions. It is largest where each instruction does little: tight loops, array elements and `Variant` arithmetic.

Native code is at least as fast as P-code in every program. The least is gained by `collections`, where all time is spent in the `Collection` of the VB6 runtime, and by `late`, where the VM finds the methods.
