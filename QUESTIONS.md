# Open questions

Work goes on with the answer under **Now**. Write yours after **Answer**, a question that is settled moves to `PLAN.md`.

## Before the repository becomes public

1. **Commit identity.** Commits use the name and email set in git on this machine, which is a work identity. Changing it later rewrites the history.
   - Now: left as it is.
   - Answer:
2. **Copyright holder in `LICENSE`.**
   - Now: "The VeryBasic Authors".
   - Answer:

## Language

3. **Results where VB6 looks wrong.** `True \ "12"` and `True Mod "12"` convert the string to Boolean in VB6, so the first is `True` and the second `False`. Adding a number to a date that gets out of range is error 5 instead of 6. Copy this too?
   - Now: no. The string is converted to a number and the error is 6 (Overflow).
   - Answer:
4. **Which VB6 is the reference.** Native code multiplies two Byte values without an overflow check and calculates `Mod` of Byte values wrong. P-code, which is also what the VB6 IDE runs, is right.
   - Now: P-code.
   - Answer:
5. **Last digit of a division by Currency.** VB6 keeps more precision, so `7 / 12.3456` ends in 4 there and in 5 here.
   - Now: left different.
   - Answer:
6. **Numbers as text.** `CStr(1.5)` follows the regional settings as in VB6, so a program can print `1,5` on one computer and `1.5` on another.
   - Now: same as VB6.
   - Answer:
7. **`a&b` without spaces.** VB6 reads `a&` as a name with the type sign of Long and reports an error. Accept it as joining strings?
   - Now: yes, when a name follows directly after `&`.
   - Answer:

## Tools

8. **Numbers of compile errors.** Errors at run time keep the numbers of VB6. Compile errors start at 1001.
   - Now: as described.
   - Answer:
9. **Code page of redirected output.** Output to a file or pipe uses the code page of the console, or UTF-8 when there is no console. Always use UTF-8?
   - Now: the code page of the console, so that `veb run x.veb | find "..."` works in cmd.
   - Answer:
10. **Speed.** The VM needs 2 to 4.5 times the time of VB6 P-code (`test\bench\run-bench.ps1`). Is that enough for now?
    - Now: yes, M2 comes first. The benchmark is repeated in every milestone.
    - Answer:
