# Open questions

Work goes on with the answer under **Now**. Write yours after **Answer**, a question that is settled moves to `PLAN.md`.

## Debugger

1. **Type of a `ByRef` parameter changed during the call.** The variable of the caller has the old type, so the parameter cannot refer to it any more. End the session as VB6 does, or continue with a copy?
   - Now: a copy of the value. Changes made after the edit do not reach the caller.
   - Answer:
2. **Breakpoints in procedures called with `?` and `!`.** VB6 stops at them, so two calls are then paused at once.
   - Now: they are ignored, and only errors are reported.
   - Answer:
3. **Current line moved above lines that have already run.** Follow the line or stay at the place?
   - Now: when two lines change places the debugger follows the current line, so the other one runs again. When the line moves further it stays at the place.
   - Answer:
