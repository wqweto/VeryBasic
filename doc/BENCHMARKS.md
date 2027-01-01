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

## Crypto modules

The speed of the modules of [wqweto/SHA256](https://github.com/wqweto/SHA256), hashes and ciphers in plain VB6, on the same computer. Its `test/benchmark` was imported with `veb import` and not changed. The numbers are MB/s with blocks of 1 MB, more is better, the best of three runs, one program at a time.

- VB6 is native code. Its projects have all optimizations on, so there are no checks of `Long` overflow and array bounds. The projects of twinBASIC have none either. They were made in October 2026 with its LLVM backend.
- `--native` and `--optimize` keep these checks. The column without checks is `veb build --optimize --unchecked --cc-options -O2`, which is closest to the others. Here `-O2` is worth up to 40% more than `-Os`. All three are for x86.
- twinBASIC compiles other code in many of the modules: its operators for shifts and rotations, and `LongLong`. VB6 and VeryBasic have neither and calculate the same with `And`, `*` and `\`, and with numbers of 64 bits in a `Variant`, which is why `sha512`, `blake2b` or `x25519` are slow in both. The modules need `LongLong` for x64, so there is no x64 column of VeryBasic.
- In VB6, and in twinBASIC for x86, `ghash` and all rows with `gcm` use machine code with an instruction of the processor. They write a jump to it over the code of a procedure, which does nothing in VeryBasic, so there the work is done in Basic.
- The rows with `sliced` are other modules for the same algorithm, for compilers without numbers of 64 bits.

| | VB6 | `--native` | `--optimize` | `--optimize`, without checks | twinBASIC x86 | twinBASIC x64 |
|---|---:|---:|---:|---:|---:|---:|
| `md5` | 232 | 22.1 | 52.1 | 232 | 579 | 716 |
| `sha1` | 109 | 10.4 | 35.0 | 173 | 420 | 408 |
| `sha224` | 39.2 | 5.00 | 18.6 | 75.9 | 303 | 338 |
| `sha256` | 38.9 | 5.00 | 18.7 | 75.8 | 303 | 339 |
| `sha384` | 0.81 | 0.40 | 0.60 | 0.68 | 253 | 523 |
| `sha384` sliced | 22.6 | 4.50 | 17.6 | 35.3 | 28.7 | 36.1 |
| `sha512` | 0.81 | 0.40 | 0.60 | 0.68 | 252 | 524 |
| `sha512` sliced | 22.6 | 4.50 | 17.7 | 35.5 | 29.0 | 36.2 |
| `sha3-256` | 1.10 | 0.53 | 0.84 | 0.95 | 75.8 | 111 |
| `sha3-256` sliced | 59.5 | 3.60 | 36.4 | 39.0 | 128 | 170 |
| `sha3-512` | 0.58 | 0.28 | 0.44 | 0.50 | 42.5 | 63.2 |
| `sha3-512` sliced | 32.1 | 1.90 | 19.7 | 21.0 | 72.3 | 98.0 |
| `shake128` | 1.30 | 0.66 | 1.00 | 1.20 | 91.3 | 132 |
| `shake128` sliced | 71.4 | 4.40 | 44.4 | 47.6 | 155 | 201 |
| `ripemd160` | 15.3 | 6.90 | 19.4 | 111 | 220 | 264 |
| `blake2s` | 66.7 | 8.20 | 25.4 | 90.0 | 108 | 163 |
| `blake2b` | 1.50 | 0.76 | 1.10 | 1.20 | 143 | 274 |
| `blake3` | 86.6 | 10.9 | 33.8 | 113 | 247 | 522 |
| `ascon-hash` | 0.44 | 0.22 | 0.32 | 0.36 | 75.0 | 158 |
| `ascon-hash` sliced | 36.1 | 4.30 | 56.0 | 58.9 | 119 | 130 |
| `siphash24` | 3.80 | 1.90 | 2.80 | 3.10 | 527 | 1,800 |
| `halfsiphash24` | 125 | 33.8 | 157 | 1,000 | 1,100 | 1,200 |
| `hmac-sha256` | 38.5 | 5.00 | 18.6 | 73.4 | 279 | 308 |
| `cmac-aes128` | 262 | 45.8 | 333 | 420 | 411 | 444 |
| `ghash` | 861 | 11.3 | 296 | 321 | 852 | 262 |
| `poly1305` | 65.5 | 8.00 | 66.7 | 104 | 58.6 | 65.9 |
| `aes-128-cbc` | 327 | 45.4 | 334 | 422 | 402 | 438 |
| `aes-128-ctr` | 312 | 42.9 | 341 | 438 | 400 | 448 |
| `aes-128-gcm` | 227 | 8.50 | 157 | 186 | 272 | 165 |
| `aes-128-ccm` | 142 | 22.0 | 167 | 215 | 201 | 222 |
| `aes-128-eax` | 142 | 22.0 | 168 | 215 | 203 | 224 |
| `aes-128-ocb` | 223 | 36.4 | 277 | 358 | 343 | 377 |
| `aes-128-gcm-siv` | 209 | 8.80 | 144 | 173 | 247 | 155 |
| `chacha20` | 37.9 | 14.2 | 48.1 | 307 | 230 | 349 |
| `chacha20-poly1305` | 24.0 | 5.20 | 27.9 | 77.5 | 46.7 | 55.1 |
| `ascon-aead` | 0.86 | 0.43 | 0.62 | 0.71 | 109 | 208 |
| `ascon-aead` sliced | 58.7 | 6.70 | 99.7 | 106 | 178 | 208 |
| `tea` | 106 | 12.9 | 35.8 | 171 | 373 | 414 |
| `aes-256-cbc` | 246 | 33.2 | 256 | 319 | 308 | 328 |
| `aes-256-ctr` | 238 | 32.1 | 260 | 330 | 306 | 335 |
| `aes-256-gcm` | 185 | 8.10 | 137 | 163 | 225 | 147 |
| `aes-128-cbc-dec` | 316 | 36.9 | 333 | 408 | 391 | 411 |
| `aes-128-gcm-dec` | 224 | 5.30 | 152 | 182 | 268 | 161 |
| `aes-128-ccm-dec` | 139 | 16.8 | 164 | 210 | 197 | 219 |
| `aes-128-eax-dec` | 139 | 16.9 | 163 | 211 | 199 | 220 |
| `aes-128-ocb-dec` | 220 | 30.4 | 274 | 354 | 338 | 367 |
| `aes-128-gcm-siv-dec` | 205 | 5.10 | 142 | 171 | 244 | 151 |
| `chacha20-poly1305-dec` | 19.0 | 2.50 | 22.8 | 74.4 | 41.1 | 49.6 |
| `ascon-aead-dec` | 0.29 | 0.14 | 0.21 | 0.24 | 112 | 227 |
| `ascon-aead-dec` sliced | 52.9 | 3.40 | 96.5 | 103 | 186 | 209 |
| `tea-dec` | 101 | 8.50 | 29.9 | 132 | 329 | 342 |
| `aes-256-gcm-dec` | 183 | 5.00 | 133 | 159 | 220 | 143 |

Operations per second:

| | VB6 | `--native` | `--optimize` | `--optimize`, without checks | twinBASIC x86 | twinBASIC x64 |
|---|---:|---:|---:|---:|---:|---:|
| `x25519-keygen` | 46.5 | 22.6 | 40.5 | 48.2 | 868 | 1,730 |
| `x25519-derive` | 46.1 | 22.5 | 40.4 | 47.9 | 867 | 1,722 |
| `ed25519-sign` | 8.12 | 2.85 | 6.28 | 8.39 | 249 | 501 |
| `ed25519-verify` | 8.17 | 2.85 | 6.30 | 8.46 | 249 | 503 |
| `pbkdf2-sha256` | 134 | 19.3 | 92.4 | 223 | 530 | 712 |
| `hkdf-sha256` | 65,164 | 9,560 | 71,269 | 107,453 | 247,481 | 338,935 |
| `argon2id` | 4.91 | 2.30 | 3.46 | 3.78 | 963 | 1,685 |
| `scrypt` | 24.7 | 8.01 | 27.3 | 70.6 | 184 | 250 |

VB6 and all three builds of VeryBasic pass the test vectors of the repository. Its README says that they do not run yet with the LLVM backend of twinBASIC.
