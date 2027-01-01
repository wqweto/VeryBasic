# Benchmarks

Times of the programs in `test/bench`, measured with `test\bench\run-bench.ps1` on an Intel Core i9-12900K, after phase 4. The scripts compile the same source with VB6, as P-code and as native code. The native code of VeryBasic is made with TCC, which comes with `veb` and is used by `--native`, and with Clang 18, by `--native llvm`. The time of an empty program is subtracted, and each time is the best of three runs, so 5 ms more or less mean nothing.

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
| `loop`, 200 million rounds | 159 | 197 | 158 |
| `calls`, Fibonacci of 38 | 118 | 114 | 119 |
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

Clang gets `-Os`, because it makes a third less code and is nearly always as fast as `-O2`, which `--cc-options -O2` chooses. It is slower in `sum`, which needs 42 ms with `-O2`, and a little in `late`. `loop` and `calls` are the only ones where VB6 is as fast, because there both do the same work: arithmetic with a check for overflow, and calls with a check of the stack. The programs of VB6 have all checks too.

Sizes of built files for x86, in KB. Those with bytecode are the stub and the program, and need `msvbvm60.dll`. Native ones need only DLL files of Windows.

| | bytecode | `--native` | `--native llvm` |
|---|---|---|---|
| `calls` | 312 | 198 | 56 |
| `string` | 312 | 200 | 56 |
| `veb-ide.exe` | 1052 | 4756 | 3312 |

## Crypto modules

The speed of the modules of [wqweto/SHA256](https://github.com/wqweto/SHA256), hashes and ciphers in plain VB6, on the same computer. Its `test/benchmark` was imported with `veb import` and not changed. The numbers are MB/s with blocks of 1 MB, more is better, the best of three runs, one program at a time.

- VB6 is native code. Its projects have all optimizations on, so there are no checks of `Long` overflow and array bounds. The projects of twinBASIC have none either. They were made in October 2026 with its LLVM backend.
- `--native`, which is TCC, and `--native llvm` keep these checks. The columns without checks are `veb build --native llvm --unchecked --cc-options -O2`, which is closest to the others. VB6 has 39 MB/s for `md5` and 12 MB/s for `sha256` when its projects keep the checks.
- twinBASIC compiles other code in many of the modules: its operators for shifts and rotations. VB6 and VeryBasic have none and calculate the same with `And`, `*` and `\`. VeryBasic finds the functions of the modules that do this and puts the instruction of the processor in their place.
- The modules use `LongLong` when `VBA7` says that there is one, as in VeryBasic and twinBASIC. VB6 has numbers of 64 bits only in a `Variant`, which is why `sha512`, `blake2b` or `x25519` are slow there. `argon2id` uses a `Variant` in VeryBasic for x86 too, because its module also looks at `WIN64`.
- For x86, `ghash` and all rows with `gcm` use machine code with an instruction of the processor. The module writes a jump to it over the code of a procedure. For x64 it has none and does the work in Basic.
- The rows with `sliced` are other modules for the same algorithm, for compilers without numbers of 64 bits.

| | VB6 | `--native` | `--native llvm` | without checks | without checks, x64 | twinBASIC x86 | twinBASIC x64 |
|---|---:|---:|---:|---:|---:|---:|---:|
| `md5` | 232 | 31.2 | 57.4 | 347 | 358 | 579 | 716 |
| `sha1` | 109 | 22.4 | 47.3 | 343 | 334 | 420 | 408 |
| `sha224` | 39.2 | 10.9 | 24.6 | 182 | 159 | 303 | 338 |
| `sha256` | 38.9 | 11.0 | 24.6 | 182 | 159 | 303 | 339 |
| `sha384` | 0.81 | 10.2 | 28.5 | 33.0 | 39.2 | 253 | 523 |
| `sha384` sliced | 22.6 | 4.60 | 16.7 | 36.1 | 37.5 | 28.7 | 36.1 |
| `sha512` | 0.81 | 10.3 | 28.3 | 33.1 | 39.1 | 252 | 524 |
| `sha512` sliced | 22.6 | 4.60 | 16.7 | 36.2 | 37.6 | 29.0 | 36.2 |
| `sha3-256` | 1.10 | 7.80 | 55.5 | 66.5 | 101 | 75.8 | 111 |
| `sha3-256` sliced | 59.5 | 4.50 | 95.5 | 110 | 128 | 128 | 170 |
| `sha3-512` | 0.58 | 4.30 | 31.0 | 37.1 | 57.6 | 42.5 | 63.2 |
| `sha3-512` sliced | 32.1 | 2.40 | 55.2 | 61.4 | 72.4 | 72.3 | 98.0 |
| `shake128` | 1.30 | 9.50 | 67.0 | 80.2 | 121 | 91.3 | 132 |
| `shake128` sliced | 71.4 | 5.60 | 114 | 133 | 154 | 155 | 201 |
| `ripemd160` | 15.3 | 11.5 | 22.7 | 156 | 168 | 220 | 264 |
| `blake2s` | 66.7 | 14.6 | 32.7 | 197 | 235 | 108 | 163 |
| `blake2b` | 1.50 | 16.5 | 39.3 | 46.8 | 54.8 | 143 | 274 |
| `blake3` | 86.6 | 19.2 | 43.2 | 214 | 300 | 247 | 522 |
| `ascon-hash` | 0.44 | 7.10 | 18.5 | 19.2 | 33.4 | 75.0 | 158 |
| `ascon-hash` sliced | 36.1 | 4.20 | 56.1 | 60.7 | 62.2 | 119 | 130 |
| `siphash24` | 3.80 | 47.8 | 131 | 145 | 195 | 527 | 1,800 |
| `halfsiphash24` | 125 | 33.8 | 154 | 1,000 | 1,200 | 1,100 | 1,200 |
| `hmac-sha256` | 38.5 | 10.9 | 24.5 | 170 | 151 | 279 | 308 |
| `cmac-aes128` | 262 | 45.5 | 330 | 426 | 482 | 411 | 444 |
| `ghash` | 861 | 194 | 715 | 856 | 332 | 852 | 262 |
| `poly1305` | 65.5 | 8.10 | 59.9 | 103 | 72.7 | 58.6 | 65.9 |
| `aes-128-cbc` | 327 | 44.7 | 329 | 421 | 475 | 402 | 438 |
| `aes-128-ctr` | 312 | 43.7 | 335 | 445 | 508 | 400 | 448 |
| `aes-128-gcm` | 227 | 35.9 | 227 | 292 | 200 | 272 | 165 |
| `aes-128-ccm` | 142 | 22.3 | 165 | 217 | 247 | 201 | 222 |
| `aes-128-eax` | 142 | 22.2 | 166 | 217 | 247 | 203 | 224 |
| `aes-128-ocb` | 223 | 36.5 | 283 | 362 | 398 | 343 | 377 |
| `aes-128-gcm-siv` | 209 | 32.3 | 200 | 261 | 183 | 247 | 155 |
| `chacha20` | 37.9 | 14.2 | 51.4 | 324 | 388 | 230 | 349 |
| `chacha20-poly1305` | 24.0 | 5.10 | 27.7 | 78.1 | 61.3 | 46.7 | 55.1 |
| `ascon-aead` | 0.86 | 10.4 | 24.3 | 24.8 | 52.0 | 109 | 208 |
| `ascon-aead` sliced | 58.7 | 6.80 | 97.3 | 108 | 110 | 178 | 208 |
| `tea` | 106 | 22.5 | 43.4 | 259 | 301 | 373 | 414 |
| `aes-256-cbc` | 246 | 33.7 | 251 | 317 | 356 | 308 | 328 |
| `aes-256-ctr` | 238 | 32.8 | 256 | 331 | 371 | 306 | 335 |
| `aes-256-gcm` | 185 | 28.1 | 187 | 239 | 174 | 225 | 147 |
| `aes-128-cbc-dec` | 316 | 37.2 | 329 | 411 | 413 | 391 | 411 |
| `aes-128-gcm-dec` | 224 | 30.1 | 222 | 287 | 195 | 268 | 161 |
| `aes-128-ccm-dec` | 139 | 17.1 | 162 | 212 | 241 | 197 | 219 |
| `aes-128-eax-dec` | 139 | 17.2 | 162 | 212 | 241 | 199 | 220 |
| `aes-128-ocb-dec` | 220 | 30.5 | 276 | 355 | 387 | 338 | 367 |
| `aes-128-gcm-siv-dec` | 205 | 27.0 | 194 | 256 | 179 | 244 | 151 |
| `chacha20-poly1305-dec` | 19.0 | 2.60 | 22.5 | 74.5 | 55.0 | 41.1 | 49.6 |
| `ascon-aead-dec` | 0.29 | 6.20 | 19.4 | 20.0 | 45.9 | 112 | 227 |
| `ascon-aead-dec` sliced | 52.9 | 3.50 | 95.9 | 106 | 106 | 186 | 209 |
| `tea-dec` | 101 | 17.4 | 32.6 | 252 | 252 | 329 | 342 |
| `aes-256-gcm-dec` | 183 | 23.0 | 182 | 234 | 169 | 220 | 143 |

Operations per second:

| | VB6 | `--native` | `--native llvm` | without checks | without checks, x64 | twinBASIC x86 | twinBASIC x64 |
|---|---:|---:|---:|---:|---:|---:|---:|
| `x25519-keygen` | 46.5 | 84.4 | 271 | 1,053 | 2,545 | 868 | 1,730 |
| `x25519-derive` | 46.1 | 83.1 | 270 | 1,058 | 2,538 | 867 | 1,722 |
| `ed25519-sign` | 8.12 | 17.7 | 76.0 | 301 | 721 | 249 | 501 |
| `ed25519-verify` | 8.17 | 17.6 | 75.3 | 303 | 729 | 249 | 503 |
| `pbkdf2-sha256` | 134 | 44.2 | 111 | 394 | 429 | 530 | 712 |
| `hkdf-sha256` | 65,164 | 21,856 | 80,114 | 182,623 | 206,193 | 247,481 | 338,935 |
| `argon2id` | 4.91 | 4.21 | 8.38 | 8.38 | 153 | 963 | 1,685 |
| `scrypt` | 24.7 | 14.6 | 34.9 | 107 | 114 | 184 | 250 |

VB6 and all four builds of VeryBasic pass the test vectors of the repository. Its README says that they do not run yet with the LLVM backend of twinBASIC.
