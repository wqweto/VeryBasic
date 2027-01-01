VeryBasic @Version@
https://github.com/wqweto/VeryBasic

A language based on the VB6 core, with its own compiler, interpreter,
debugger and IDE.


Start

There is nothing to install. Put the folder anywhere and start veb-ide.exe,
or add the folder to the PATH and use the console:

    veb new hello
    cd hello
    veb run
    veb build

"veb help" shows all commands. "veb import project.vbp" converts a program of
VB6, or a group of projects.


Files

    veb.exe         compiler, interpreter and console debugger
    veb-ide.exe     IDE, it needs veb.exe
    veb-x64.exe     runs and debugs programs of 64 bits for "veb run --x64"
                    and for the IDE, it needs 64-bit Windows
    Runtime         what "veb build" makes programs from. Built programs do
                    not need any of these files

"veb build --native llvm" and "veb build --native vs" use Clang or Visual
Studio for optimized programs, when they are installed. Help > Install LLVM
in the IDE downloads Clang from GitHub and installs it.

Windows XP is the oldest version. veb.exe and the 32-bit programs without
native code use msvbvm60.dll, which is a part of Windows.


Licenses

VeryBasic has the license MIT, see LICENSE.txt.

Runtime\veb-tcc-x86.dll and Runtime\veb-tcc-x64.dll contain TinyCC, which has
the license LGPL 2.1, see Runtime\veb-tcc-license.txt. Its source and the
script that compiles these files are in third_party and build at the address
above. Built programs contain nothing of it.

The icons of the IDE are from Fugue Icons by Yusuke Kamiyamane,
https://p.yusukekamiyamane.com, licensed under Creative Commons Attribution
3.0, https://creativecommons.org/licenses/by/3.0.
