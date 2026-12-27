# Works with the window of the debugger as a user does, on the desktop of the tests
#
# Each step is a line of text, and the driver returns what the window shows:
#   menu <caption>         chooses a menu item and waits until the program stops
#   post <caption>         the same without waiting, for a program that keeps running or for a dialog
#   key <F5, F8 ...>       presses a key in the source text
#   goto <line> [column]   moves the caret
#   line <line> <text>     replaces a line and leaves it
#   insert <line> <text>   adds a line before this one
#   gutter <line>          clicks next to a line
#   button <caption>       clicks a button
#   pick <list> <item>     selects an item of a list, from 0; double does the same with a double click
#   immediate <text>       types a line in the Immediate window
#   dialog <text>|<text>   fills the text boxes of a dialog and chooses OK
#   wait <text>            waits until the status line has this text
#   show <part>            stack, locals, globals, watches, status, notice, marks, tip, immediate, title, line <number>
. (Join-Path (Split-Path $PSScriptRoot) 'build\run-program.ps1')
if (-not ('VeryBasic.WindowDriver' -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace VeryBasic
{
    public class WindowDriver
    {
        const uint WM_CLOSE = 0x10, WM_SETTEXT = 0xC, WM_GETTEXT = 0xD, WM_GETTEXTLENGTH = 0xE, WM_KEYDOWN = 0x100, WM_KEYUP = 0x101, WM_CHAR = 0x102, WM_COMMAND = 0x111;
        const uint WM_LBUTTONDOWN = 0x201, WM_LBUTTONUP = 0x202, WM_LBUTTONDBLCLK = 0x203;
        const uint EM_SETSEL = 0xB1, EM_LINEINDEX = 0xBB, EM_LINELENGTH = 0xC1, EM_REPLACESEL = 0xC2, EM_GETLINECOUNT = 0xBA, EM_GETFIRSTVISIBLELINE = 0xCE, BM_CLICK = 0xF5;
        const uint LB_GETCOUNT = 0x18B, LB_GETTEXT = 0x189, LB_GETTEXTLEN = 0x18A, LB_GETITEMRECT = 0x198, LB_GETCURSEL = 0x188;

        readonly string m_title;
        IntPtr m_window;

        public WindowDriver(string title) { m_title = title; }

        // performs all steps on a thread of the other desktop
        public static string[] Run(string title, string[] steps, int timeout)
        {
            string[] result = null;
            Exception error = null;
            Thread thread = new Thread(delegate()
            {
                try
                {
                    IntPtr desktop = CreateDesktop("VeryBasicTests", IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero);
                    if (desktop == IntPtr.Zero || !SetThreadDesktop(desktop)) throw new Exception("No desktop");
                    result = new WindowDriver(title).Perform(steps, timeout);
                }
                catch (Exception ex) { error = ex; }
            });
            thread.IsBackground = true;
            thread.Start();
            thread.Join();
            if (error != null) return new string[] { "Driver: " + error.Message };
            return result;
        }

        string[] Perform(string[] steps, int timeout)
        {
            List<string> output = new List<string>();
            Stopwatch watch = Stopwatch.StartNew();
            while (Find() == IntPtr.Zero || !Title().Contains("["))
            {
                if (watch.ElapsedMilliseconds > timeout) { output.Add("No window"); return output.ToArray(); }
                Thread.Sleep(20);
            }
            WaitIdle(timeout);
            foreach (string step in steps)
            {
                if (step.Trim() == "") continue;
                output.Add("> " + step);
                try { string text = Step(step, timeout); if (text != "") output.Add(text); }
                catch (Exception ex) { output.Add("Driver: " + ex.Message); break; }
            }
            if (IsWindow(m_window))
            {
                PostMessage(m_window, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                // the question about changes gets No
                for (int count = 0; count < 50 && IsWindow(m_window); count++)
                {
                    IntPtr dialog = GetWindow(m_window, 6);
                    if (dialog != IntPtr.Zero && Class(dialog) == "#32770") PostMessage(dialog, WM_COMMAND, new IntPtr(7), IntPtr.Zero);
                    Thread.Sleep(20);
                }
            }            return output.ToArray();
        }

        string Step(string step, int timeout)
        {
            int space = step.IndexOf(' ');
            string command = space < 0 ? step : step.Substring(0, space);
            string rest = space < 0 ? "" : step.Substring(space + 1);
            string[] words = rest.Split(new char[] { ' ' }, 2);
            IntPtr edit = Child("RichEdit20W", 0);
            int start;
            // edits and breakpoints of a running program do not stop it
            if (Title().Contains("[running]")) timeout = -timeout;
            switch (command)
            {
            case "menu":
                Post(m_window, WM_COMMAND, MenuItem(rest), 0);
                WaitIdle(timeout);
                break;
            case "post":
                Post(m_window, WM_COMMAND, MenuItem(rest), 0);
                Thread.Sleep(150);
                break;
            case "key":
                int key = 0x6F + int.Parse(rest.Substring(1));
                Post(edit, WM_KEYDOWN, key, 0);
                Post(edit, WM_KEYUP, key, 0);
                WaitIdle(timeout);
                break;
            case "goto":
                start = Send(edit, EM_LINEINDEX, int.Parse(words[0]) - 1, 0) + (words.Length > 1 ? int.Parse(words[1]) - 1 : 0);
                Send(edit, EM_SETSEL, start, start);
                Thread.Sleep(120);
                break;
            case "line":
                start = Send(edit, EM_LINEINDEX, int.Parse(words[0]) - 1, 0);
                Send(edit, EM_SETSEL, start, start + Send(edit, EM_LINELENGTH, start, 0));
                SendMessage(edit, EM_REPLACESEL, new IntPtr(1), words.Length > 1 ? words[1] : "");
                LeaveLine(edit, int.Parse(words[0]));
                WaitIdle(timeout);
                break;
            case "insert":
                start = Send(edit, EM_LINEINDEX, int.Parse(words[0]) - 1, 0);
                Send(edit, EM_SETSEL, start, start);
                SendMessage(edit, EM_REPLACESEL, new IntPtr(1), (words.Length > 1 ? words[1] : "") + "\r");
                LeaveLine(edit, int.Parse(words[0]));
                WaitIdle(timeout);
                break;
            case "gutter":
                IntPtr gutter = Gutter();
                RECT area;
                GetClientRect(gutter, out area);
                // all lines have the same height
                int line = int.Parse(rest) - 1 - Send(edit, EM_GETFIRSTVISIBLELINE, 0, 0);
                int height = LineHeight(edit);
                Click(gutter, 8, line * height + height / 2, false);
                WaitIdle(timeout);
                break;
            case "button":
                PostMessage(Find(m_window, "ThunderRT6CommandButton", rest), BM_CLICK, IntPtr.Zero, IntPtr.Zero);
                WaitIdle(timeout);
                break;
            case "pick":
            case "double":
                RECT item;
                IntPtr list = List(words[0]);
                SendMessage(list, LB_GETITEMRECT, new IntPtr(int.Parse(words[1])), out item);
                Click(list, item.Left + 4, item.Top + 4, command == "double");
                WaitIdle(timeout);
                break;
            case "immediate":
                IntPtr text = Immediate();
                foreach (char ch in rest) Post(text, WM_CHAR, ch, 0);
                Post(text, WM_CHAR, 13, 0);
                WaitIdle(timeout);
                break;
            case "dialog":
                Dialog(rest.Split('|'), timeout);
                WaitIdle(timeout);
                break;
            case "wait":
                Stopwatch watch = Stopwatch.StartNew();
                while (!Text(Status()).Contains(rest))
                {
                    if (watch.ElapsedMilliseconds > Math.Abs(timeout)) throw new Exception("The status is " + Text(Status()));
                    Thread.Sleep(20);
                }
                break;
            case "show":
                return Show(words[0], words.Length > 1 ? words[1] : "", edit);
            default:
                throw new Exception("Unknown step " + command);
            }
            return "";
        }

        string Show(string part, string argument, IntPtr edit)
        {
            switch (part)
            {
            case "status": return Text(Status());
            case "title": return Title();
            case "marks": return Text(Gutter());
            case "immediate": return Text(Immediate());
            case "line": return Line(edit, int.Parse(argument));
            case "tip":
                IntPtr tip = Children(m_window).Where(child => Class(child) == "ThunderRT6PictureBoxDC" && GetParent(child) == m_window).OrderBy(child => { RECT box; GetClientRect(child, out box); return box.Bottom; }).First();
                return IsWindowVisible(tip) ? Text(tip).Trim() : "none";
            case "notice":
                IntPtr notice = Children(m_window).Where(child => Class(child) == "ThunderRT6TextBox" && GetParent(child) != m_window).First();
                return IsWindowVisible(notice) ? Text(notice).TrimEnd() : "none";
            default: return Items(List(part));
            }
        }

        string Line(IntPtr edit, int line)
        {
            string[] lines = Text(edit).Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
            return lines[line - 1];
        }

        void LeaveLine(IntPtr edit, int line)
        {
            // the edit counts when the caret is on another line
            Thread.Sleep(120);
            int other = Send(edit, EM_LINEINDEX, line == 1 ? 1 : 0, 0);
            Send(edit, EM_SETSEL, other, other);
            Thread.Sleep(120);
        }

        int LineHeight(IntPtr edit)
        {
            // from the positions of the first two lines, EM_POSFROMCHAR without a pointer
            int first = Send(edit, EM_GETFIRSTVISIBLELINE, 0, 0);
            int top = Send(edit, 0xD6, Send(edit, EM_LINEINDEX, first, 0), 0) >> 16;
            return (Send(edit, 0xD6, Send(edit, EM_LINEINDEX, first + 1, 0), 0) >> 16) - top;
        }

        void Dialog(string[] texts, int timeout)
        {
            Stopwatch watch = Stopwatch.StartNew();
            IntPtr dialog = IntPtr.Zero;
            while (true)
            {
                dialog = GetWindow(m_window, 6);
                if (dialog != IntPtr.Zero && dialog != m_window && IsWindowVisible(dialog)) break;
                if (watch.ElapsedMilliseconds > timeout) throw new Exception("No dialog");
                Thread.Sleep(20);
            }
            Thread.Sleep(50);
            IntPtr[] boxes = Children(dialog).Where(child => Class(child) == "Edit" || Class(child) == "ThunderRT6TextBox").OrderBy(child => Top(child)).ToArray();
            for (int index = 0; index < texts.Length && index < boxes.Length; index++) SendMessage(boxes[index], WM_SETTEXT, IntPtr.Zero, texts[index]);
            IntPtr button = Children(dialog).Where(child => Class(child).EndsWith("Button") && Text(child) == "OK").First();
            PostMessage(button, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
            Thread.Sleep(100);
        }

        void Click(IntPtr window, int x, int y, bool twice)
        {
            Post(window, WM_LBUTTONDOWN, 1, y << 16 | x);
            Post(window, WM_LBUTTONUP, 0, y << 16 | x);
            if (twice)
            {
                Post(window, WM_LBUTTONDBLCLK, 1, y << 16 | x);
                Post(window, WM_LBUTTONUP, 0, y << 16 | x);
            }
        }

        void WaitIdle(int timeout)
        {
            // what was posted is handled first, a timer of the window needs 50 ms
            if (timeout < 0) { Thread.Sleep(400); return; }
            Stopwatch watch = Stopwatch.StartNew();
            int quiet = 0;
            while (quiet < 6)
            {
                Thread.Sleep(20);
                quiet = !IsWindow(m_window) || !Title().Contains("[running]") ? quiet + 1 : 0;
                if (watch.ElapsedMilliseconds > timeout) throw new Exception("The program is still running");
            }
        }

        IntPtr Find()
        {
            m_window = IntPtr.Zero;
            foreach (IntPtr window in Windows()) if (Class(window) == "ThunderRT6FormDC" && Text(window).StartsWith(m_title)) m_window = window;
            return m_window;
        }

        static IntPtr Find(IntPtr parent, string name, string caption)
        {
            foreach (IntPtr child in Children(parent)) if (Class(child) == name && Text(child) == caption && IsWindowVisible(child)) return child;
            throw new Exception("No button " + caption);
        }

        int MenuItem(string caption)
        {
            IntPtr menu = GetMenu(m_window);
            for (int first = 0; first < GetMenuItemCount(menu); first++)
            {
                IntPtr items = GetSubMenu(menu, first);
                for (int index = 0; index < GetMenuItemCount(items); index++)
                {
                    StringBuilder text = new StringBuilder(200);
                    GetMenuString(items, index, text, text.Capacity, 0x400);
                    if (text.ToString().Split('\t')[0].Replace("&", "") == caption) return GetMenuItemID(items, index);
                }
            }
            throw new Exception("No menu item " + caption);
        }

        IntPtr Child(string name, int index) { return Children(m_window).Where(child => Class(child) == name).ElementAt(index); }
        IntPtr Gutter() { IntPtr parent = GetParent(Child("RichEdit20W", 0)); return Children(parent).Where(child => Class(child) == "ThunderRT6PictureBoxDC").First(); }
        IntPtr[] Boxes() { return Children(m_window).Where(child => Class(child) == "ThunderRT6TextBox" && GetParent(child) == m_window).OrderBy(child => Top(child)).ToArray(); }
        IntPtr Immediate() { return Boxes()[0]; }
        IntPtr Status() { return Boxes()[1]; }
        string Title() { return Text(m_window); }

        IntPtr List(string name)
        {
            int index = Array.IndexOf(new string[] { "stack", "locals", "globals", "watches" }, name);
            if (index < 0) throw new Exception("No list " + name);
            return Children(m_window).Where(child => Class(child) == "ThunderRT6ListBox").OrderBy(child => Top(child)).ElementAt(index);
        }

        static string Items(IntPtr list)
        {
            StringBuilder result = new StringBuilder();
            int count = Send(list, LB_GETCOUNT, 0, 0);
            int selected = Send(list, LB_GETCURSEL, 0, 0);
            for (int index = 0; index < count; index++)
            {
                StringBuilder text = new StringBuilder(Send(list, LB_GETTEXTLEN, index, 0) + 1);
                SendMessage(list, LB_GETTEXT, new IntPtr(index), text);
                result.Append(index == selected ? "* " : "  ").Append(text).Append("\n");
            }
            return result.ToString().TrimEnd('\n');
        }

        static List<IntPtr> Windows()
        {
            List<IntPtr> windows = new List<IntPtr>();
            EnumWindows(delegate(IntPtr window, IntPtr data) { windows.Add(window); return true; }, IntPtr.Zero);
            return windows;
        }

        static List<IntPtr> Children(IntPtr parent)
        {
            List<IntPtr> windows = new List<IntPtr>();
            EnumChildWindows(parent, delegate(IntPtr window, IntPtr data) { windows.Add(window); return true; }, IntPtr.Zero);
            return windows;
        }

        static int Top(IntPtr window) { RECT area; GetWindowRect(window, out area); return area.Top; }
        static string Class(IntPtr window) { StringBuilder text = new StringBuilder(100); GetClassName(window, text, 100); return text.ToString(); }

        static string Text(IntPtr window)
        {
            StringBuilder text = new StringBuilder(Send(window, WM_GETTEXTLENGTH, 0, 0) + 1);
            SendMessage(window, WM_GETTEXT, new IntPtr(text.Capacity), text);
            return text.ToString().Replace("\r", "");
        }

        static int Send(IntPtr window, uint message, int wparam, int lparam)
        {
            IntPtr result;
            if (SendMessageTimeout(window, message, new IntPtr(wparam), new IntPtr(lparam), 2, 5000, out result) == IntPtr.Zero && IsWindow(window)) throw new Exception("The window does not answer");
            return result.ToInt32();
        }

        static void Post(IntPtr window, uint message, int wparam, int lparam) { PostMessage(window, message, new IntPtr(wparam), new IntPtr(lparam)); }

        delegate bool EnumProc(IntPtr window, IntPtr data);
        [StructLayout(LayoutKind.Sequential)] struct RECT { public int Left, Top, Right, Bottom; }

        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, uint flags, uint access, IntPtr security);
        [DllImport("user32")] static extern bool SetThreadDesktop(IntPtr desktop);
        [DllImport("user32")] static extern bool EnumWindows(EnumProc proc, IntPtr data);
        [DllImport("user32")] static extern bool EnumChildWindows(IntPtr parent, EnumProc proc, IntPtr data);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wparam, StringBuilder text);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wparam, string text);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wparam, out RECT area);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr window, uint message, IntPtr wparam, IntPtr lparam, uint flags, uint timeout, out IntPtr result);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern bool PostMessage(IntPtr window, uint message, IntPtr wparam, IntPtr lparam);
        [DllImport("user32")] static extern bool IsWindow(IntPtr window);
        [DllImport("user32")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32")] static extern IntPtr GetParent(IntPtr window);
        [DllImport("user32")] static extern IntPtr GetWindow(IntPtr window, uint command);
        [DllImport("user32")] static extern bool GetWindowRect(IntPtr window, out RECT area);
        [DllImport("user32")] static extern bool GetClientRect(IntPtr window, out RECT area);
        [DllImport("user32")] static extern IntPtr GetMenu(IntPtr window);
        [DllImport("user32")] static extern IntPtr GetSubMenu(IntPtr menu, int index);
        [DllImport("user32")] static extern int GetMenuItemCount(IntPtr menu);
        [DllImport("user32")] static extern int GetMenuItemID(IntPtr menu, int index);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern int GetMenuString(IntPtr menu, int item, StringBuilder text, int size, uint flags);
    }
}
"@
}

#--- runs the debugger on a copy of a program, whose name has to be different from others that run at the same time.
#--- Returns the steps with what the window has shown, and the result of the process
function Invoke-DebugWindow([string]$Exe, [string]$File, [string]$Name, [string[]]$Steps, [int]$Timeout = 20) {
    $sFolder = Join-Path ([IO.Path]::GetTempPath()) "veb-window-$PID-$Name"
    New-Item -ItemType Directory -Force $sFolder | Out-Null
    Copy-Item $File (Join-Path $sFolder "$Name.veb")
    $oRunner = Start-ThreadJob -ArgumentList $PSScriptRoot, $Exe, $Name, $sFolder, $Timeout {
        param($sRoot, $sExe, $sName, $sFolder, $lTimeout)
        . (Join-Path (Split-Path $sRoot) 'build\run-program.ps1')
        Invoke-Program $sExe "debug --window $sName.veb" $sFolder -Timeout $lTimeout
    }
    $aOutput = [VeryBasic.WindowDriver]::Run("$Name.veb", $Steps, 1000 * $Timeout / 2)
    $oResult = $oRunner | Receive-Job -Wait -AutoRemoveJob
    Remove-Item -Recurse $sFolder
    [pscustomobject]@{ Output = ($aOutput -join "`n"); Exit = $oResult.Exit; Error = $oResult.Error; Windows = $oResult.Windows }
}