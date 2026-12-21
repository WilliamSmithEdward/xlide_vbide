# The editor in its own window

xlide can run as a program of its own, `xlide.exe`, beside an Office application whose Visual Basic
Editor is left exactly as Office ships it. This is the default (`editor.window: "standalone"` in
`settings.json`); `"vbe"` brings back the editor drawn over the VBE's frame.

## Why it is built this way

The obvious design, a separate program that drives Office from outside over COM, was weighed and
not taken. [decisions.md](decisions.md) had already rejected "an out-of-process shim that any host
could reach", and [working-with-modals.md](working-with-modals.md) records what goes wrong with it:
a call from outside is suspended inside the host for as long as a breakpoint or a dialog stands,
and killing a caller suspended that way takes Excel down. It would also need "Trust access to the
VBA project object model" turned on, which this project treats as the risk it is.

So the add-in stays. It still loads in the VBE and still does every piece of work it did before,
on the host thread: reading and writing modules, compiling, running, stepping, breakpoints. What
moved is the page. The page only ever spoke to the add-in in messages, one string of JSON in each
direction, so it can just as well speak from another process:

```text
EXCEL.EXE                                        xlide.exe
  add-in (shim)                                    top-level window
    AddInSession  ── EditorSurface ── IPageHost       WebView2 ── the editor page
                                        │                │
                                   RemotePage ══ pipe ══ StandaloneWindow
                                        │
                                  PagePipeServer   \\.\pipe\xlide-page-<pid>
```

`IPageHost` is the seam. `WebView2Surface` (the page inside the VBE's frame) and `RemotePage` (the
page in xlide.exe) both implement it, and `EditorSurface` does not know which it has. Moving the
page into xlide.exe is, to the surface, a page reload, which it already survived: it holds every
message until the new page says `ready`, then re-opens every live document, and the session's
Ready handler re-sends every state.

## The VBE left alone

With `editor.window` at `"standalone"` (read once, when the session starts), the session never:

- covers the frame (the overlay is still made, but never shown; its timers and its queue onto the
  host thread are what the surface runs on),
- starts a browser inside the VBE,
- hides the native tool windows, toolbars or Immediate window, or re-hides them when they reopen,
- floats the Locals and Watch windows off screen as ghost palettes,
- subclasses the frame, restores its saved bounds, or dresses its title bar and icon.

The VBE still follows what happens in xlide.exe: opening a module there shows its code pane in the
VBE, and a breakpoint stops in the VBE as it always has. That is the VBE behaving as Office made
it, not a change to it.

## The pipe

`\\.\pipe\xlide-page-<Office pid>`, one JSON object per line, UTF-8 (`Xlide.Vbe.Core.Standalone.
PageFrames`, which both ends compile). Every frame has its kind in `k`.

| Kind | From | Carries |
| --- | --- | --- |
| `hello` | both | `role`, `version` (protocol), `pid`, `host` (add-in only) |
| `load` | add-in | (re)load the page: sent whenever a surface takes the window |
| `page` | both | `d`: one page message, as the string it already is |
| `reveal` | add-in | the page said ready; show it |
| `focus` | add-in | focus the page, only if xlide.exe is already in front |
| `zoom` | add-in | `f`: interface text size |
| `raise` | add-in | bring the window forward (Excel grants the foreground first) |
| `notice` | add-in | `text`: something to tell the developer, shown when the session ends |
| `key` | xlide.exe | `vk`, `shift`, `ctrl`: a key claimed for the editor (F5, F8, Ctrl+S...) |

Keys are claimed in xlide.exe from the add-in's own tables (`VbeCommands.SurfaceCommandForKey`,
`VbeCommands.ForKey`), because the browser needs an answer at once and the host thread may be
stopped at a breakpoint. Each side writes from a thread of its own (`FrameWriter`), so a stalled
peer never blocks Excel or typing; a peer that stops reading altogether is disconnected once
256 MB is queued.

## Who may connect

The page's messages can do everything the editor can, so the pipe is not open to whoever finds it.
Each end checks the other by what the kernel says, not by anything the other side claims:

- The pipe is created current-user-only.
- The add-in accepts a client only when the connecting process's executable is the `xlide.exe`
  beside the shim's shared folder (`PagePipeServer.ExpectedClientPath`). Anything else is
  disconnected before a frame is read.
- xlide.exe uses a pipe only when the server process is the one its name gives and is an Office
  application, so a process that registered a look-alike name gets nothing.

One window per Office session: the pipe has one instance, and a second xlide.exe is told the
session is taken.

## Using it

1. Start Excel (or Word, PowerPoint, Access) and open the VBE once with Alt+F11. It can be closed
   again; the add-in only needs it to have existed.
2. Run `xlide.exe` from the install folder. It attaches to the newest Office session; `--pid <n>`
   picks one.
3. Closing xlide.exe leaves Office running. Closing Office closes xlide.exe.

For development, publish both and put `xlide.exe` beside the shim it should talk to:

```powershell
dotnet publish src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj -c Release -r win-x64
dotnet publish src\Xlide.App\Xlide.App.csproj -c Release -r win-x64
Copy-Item artifacts\publish\Xlide.App\release_win-x64\xlide.exe artifacts\publish\Xlide.Vbe.Shim\release_win-x64\
```

Close Office first: it keeps the shim's DLL locked while it runs. To register that shim for the
current user without the registration tool, import `tools\registry\xlide-register.reg`, which
points at `artifacts\publish\Xlide.Vbe.Shim\release_win-x64\Xlide.Vbe.Shim.dll`;
`tools\registry\xlide-unregister.reg` takes it out again.

xlide.exe must be compiled ahead of time: the browser code it shares with the shim finds the page
beside the native image that contains it (`ShimModule`), and a JIT build has no such image.

## What is not there yet

- **The VBE still has to come up once per Office session**, because the surface, and with it every
  way onto the host thread, is made over the VBE's frame. In Excel the ribbon's xlide button does
  that for you (XlideExcelAddIn, an Excel COM add-in in the same library): through
  Application.VBE when VBA project access is trusted, which never shows the VBE's window, and
  otherwise through the Visual Basic command, whose window is hidden again once xlide.exe is
  started. Word, PowerPoint and Access have no button yet. xlide.exe started by hand still says
  so when it connects too early.
- **Locals and Watch are empty** in standalone mode: they were read from the ghost palettes, which
  are exactly the VBE change this mode leaves out. Reading the native windows when the developer
  has them open is the next step.
- **The api's eval route** answers nothing in standalone mode: there is no browser in the Office
  process to run script in.
- **The installer** does not ship xlide.exe yet, nor a Start menu entry for it.
- **No Settings switch** for `editor.window` yet: it is set in `settings.json`, and takes effect
  the next time Office starts.
- **One Office session per window**; with several running, `--pid` picks.
- The Object Browser (F2) still opens as the add-in's own floating window, owned by the VBE frame.
