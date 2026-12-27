# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` at the end of phase 1 on an Intel Core i9-12900K. The scripts compile the same source with VB6, as P-code and as native code. The time of an empty program is subtracted, and each time is the best of three runs.

| Program | What it does | veb, ms | VB6 P-code, ms | VB6 native, ms | veb / P-code |
|---|---|---|---|---|---|
| `append` | Adds to a text that grows to 60,000 characters | 281 | 65 | 58 | 4.3 |
| `arrays` | Table of prime numbers in a `Byte` array | 166 | 22 | 2 | 7.4 |
| `calls` | Recursive function | 312 | 113 | 1 | 2.8 |
| `collections` | `Collection` with keys and `For Each` | 344 | 73 | 69 | 4.7 |
| `double` | `Double` arithmetic | 283 | 113 | 81 | 2.5 |
| `late` | Methods of a class through `As Object` | 168 | 112 | 108 | 1.5 |
| `loop` | `Long` arithmetic in a loop | 401 | 76 | 8 | 5.3 |
| `objects` | Methods and properties of a class | 157 | 67 | 19 | 2.3 |
| `records` | Fields of UDTs in an array | 67 | 12 | 1 | 5.4 |
| `string` | Short strings | 464 | 170 | 142 | 2.7 |
| `variants` | Arithmetic with `Variant` | 210 | 17 | 13 | 12.5 |

Where the work is done by library functions, the difference is small. It is largest where each instruction does little: tight loops, array elements and `Variant` arithmetic. Native code in phase 3 is the answer for these.

`text = text & something` does not copy the variable first, which made `append` about twice as fast.
