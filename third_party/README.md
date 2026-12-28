# Code of others

Files here are not changed. Each folder has its own license.

## tinycc

The part of [TinyCC](https://github.com/TinyCC/tinycc) that is needed to compile it for Windows, from commit `79ba990875c3c316f8cd06672896063e38f40887` of the `mob` branch, 27 November 2026. It has the license LGPL 2.1, see `tinycc/COPYING`. Some files, such as the headers in `win32/include`, have other licenses, which are in the files.

`build/make-tcc.ps1` compiles it, together with `src/Native/veb-tcc.c`, to `veb-tcc-x86.dll`, which makes the machine code for `veb build --native`. It is a separate file in the folder `Runtime` next to `veb.exe`, so it can be replaced with one that is built from changed source. VeryBasic itself has the license MIT, and the programs it builds contain nothing of TinyCC.

To take a newer commit: replace the files, change the commit above and run `build/build.ps1`. When a new file is needed, the compiler reports that it is missing. Everybody can write to the `mob` branch, so read what has changed.

## fugue-icons

The part of [Fugue Icons](https://p.yusukekamiyamane.com/) 3.5.6 by Yusuke Kamiyamane that the IDE uses, in 16, 24 and 32 pixels. They have the license [Creative Commons Attribution 3.0](https://creativecommons.org/licenses/by/3.0/), which asks for the name of the author; `Help > About VeryBasic` shows it.

`build/make-icons.ps1` makes `src/Ide/ide.res` from them. It changes the color of the icons for start and end, puts two icons together for the breakpoint, and makes the sizes that the set does not have. For another icon, copy its file here and add a line to the table in the script.
