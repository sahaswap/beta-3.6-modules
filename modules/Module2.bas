Attribute VB_Name = "Module2"
'==================================================================
' OSINT Automation Tool
'
' Runs a batch of Google OSINT searches for a customer and their
' counterparties, saves each result page as a PDF straight into
' the ECM case folder, and writes an audit trail back to the
' workbook and the shared SharePoint tracker.
'
' Headless Edge does the heavy lifting. A small worker pool lets
' a couple of searches run in parallel so a typical 20-30 search
' job finishes in a few minutes instead of the better part of ten.
'
' v3.5 adds a search-mode prompt right at the start of the run:
'   Fast      - headless, 2 workers, modest jitter. Quickest.
'   Optimised - headless, 2 workers, much wider jitter. Same
'               fingerprint as Fast, far less bursty request
'               pattern - trades run time for fewer CAPTCHA hits.
'   Visible   - real, visible Edge windows, no headless
'               fingerprint at all. Slowest; keep hands off mouse/
'               keyboard while it runs.
'
' To run: assign "SearchAndSavePDF_Direct" to your macro button.
'==================================================================

Option Explicit

' Direct Win32 imports - we reach past the VBA wrappers for things
' like foreground windows and modal dialogs because the wrappers
' don't behave well on locked-down / VDI hosts.
#If VBA7 Then
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
(ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, _
ByVal lpParameters As String, ByVal lpDirectory As String, _
ByVal nShowCmd As Long) As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" _
(ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function BringWindowToTop Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" _
(ByVal hwnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function AttachThreadInput Lib "user32" _
(ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
ByVal hwnd As LongPtr, ByVal lpText As LongPtr, _
ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExA" _
(ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, _
ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
Private Declare PtrSafe Function SendMessageGetText Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, _
ByVal lParam As String) As LongPtr
Private Declare PtrSafe Function SendMessageLen Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, _
ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextA" _
(ByVal hwnd As LongPtr, ByVal lpString As String, ByVal cch As Long) As Long
' WM_CLOSE to a worker Edge window: a normal close, so Edge writes its
' cookies before it exits (CloseWorkerBrowsers).
Private Declare PtrSafe Function PostMessage Lib "user32" Alias "PostMessageA" _
(ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, _
ByVal lParam As LongPtr) As Long
' The clipboard's text, read and put back, for Sheet1's Ctrl+V (OsddPaste).
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub MoveMemory Lib "kernel32" Alias "RtlMoveMemory" _
(ByVal dest As LongPtr, ByVal src As LongPtr, ByVal bytes As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
(ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, _
ByVal lpParameters As String, ByVal lpDirectory As String, _
ByVal nShowCmd As Long) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" _
(ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function BringWindowToTop Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" _
(ByVal hwnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function AttachThreadInput Lib "user32" _
(ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function EmptyClipboard Lib "user32" () As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function MessageBoxW Lib "user32" ( _
ByVal hwnd As Long, ByVal lpText As Long, _
ByVal lpCaption As Long, ByVal uType As Long) As Long
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" _
(ByVal hWndParent As Long, ByVal hWndChildAfter As Long, _
ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Private Declare Function SendMessageGetText Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, _
ByVal lParam As String) As Long
Private Declare Function SendMessageLen Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, _
ByVal lParam As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" _
(ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, _
ByVal lParam As Long) As Long
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As Long
Private Declare Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Sub MoveMemory Lib "kernel32" Alias "RtlMoveMemory" _
(ByVal dest As Long, ByVal src As Long, ByVal bytes As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function GetTickCount Lib "kernel32" () As Long
#End If

' Win32 MessageBox flags used by TopMostMsgBox.
Private Const MB_OK          As Long = &H0
Private Const MB_YESNO       As Long = &H4
Private Const MB_YESNOCANCEL As Long = &H3
Private Const MB_ICONERROR   As Long = &H10
Private Const MB_ICONQUESTION As Long = &H20
Private Const MB_ICONWARNING As Long = &H30
Private Const MB_ICONINFO    As Long = &H40
Private Const MB_TOPMOST     As Long = &H40000
Private Const MB_SETFOREGROUND As Long = &H10000
Private Const MB_SYSTEMMODAL As Long = &H1000
Private Const MB_DEFBUTTON2  As Long = &H100
Private Const IDOK     As Long = 1
Private Const IDYES    As Long = 6
Private Const IDNO     As Long = 7
Private Const IDCANCEL As Long = 2

' Window-message constants for reading the Save dialog filename
' field back (true paste verification).
Private Const WM_GETTEXT As Long = &HD
Private Const WM_GETTEXTLENGTH As Long = &HE
Private Const WM_CLOSE As Long = &H10

' ---- Tunables ----
' Anything above MIN_PDF_SIZE_BYTES is treated as a real PDF.
' Anything below CAPTCHA_SIZE_HINT is suspiciously small and flagged
' for a retry, since Google's interstitial/CAPTCHA pages tend to
' render tiny compared to a normal 100-result SERP.
Private Const TOOL_VERSION As String = "3.6.1"
Private Const MIN_PDF_SIZE_BYTES As Long = 5120

' Pages of Google results saved for each OSDD search other than Negative
' News, which always gets two (pages 1 and 2). One page for the rest.
Private Const SEARCH_PAGES As Long = 1
' Sheet1: counterparties 1-5 on rows 18-22 (row 23, the old Counterparty 6,
' is left empty).
Private Const CP_FIRST_ROW As Long = 18
Private Const CP_LAST_ROW As Long = 22
' The customer's row of OSDD inputs on Sheet1 (counterparties' are on
' their own rows); see StyleOsddInputs.
Private Const OSDD_CUST_ROW As Long = 14

' ---- CAPTCHA size threshold ----
' A PDF under this many BYTES is treated as a CAPTCHA / block page. This
' single constant drives EVERY CAPTCHA decision in the module: the retry
' and backoff, the circuit breaker, the human-solve window, the rescue
' cleanup, and the final safety sweep that renames block pages to
' _CAPTCHA_UNRESOLVED. Change it here and all of them move together.
'
' HISTORY - the CAPTCHA page has grown, so this has had to follow it:
'   30 KB  - too low; missed real CAPTCHAs.
'   80 KB  - set when CAPTCHA pages measured ~45-73 KB and valid result
'            pages ~148 KB+.
'   100 KB - Sep 2026. CAPTCHA pages now come in at 90-99 KB, so every
'            one of them was passing the 80 KB check and being saved as
'            a clean OSDD result.
'
' WHY 102,400 AND NOT 100,000 - THE UNITS MATTER HERE.
' This constant is in BYTES, but the "90-99 KB" figure comes from Windows
' Explorer, which divides by 1024 and rounds UP. A file Explorer shows as
' "99 KB" can therefore be anything up to 99 x 1024 = 101,376 bytes. A
' threshold of 100,000 bytes would let exactly those files through - the
' same failure this change exists to fix. 102,400 bytes is 100 KB the
' way Explorer counts, so everything it displays as 99 KB or less is
' caught.
'
' THE MARGIN IS THIN. The largest CAPTCHA seen sits only ~1 KB below this.
' If the CAPTCHA page grows even slightly again, it passes. The
' LOW-MARGIN ACCEPT log line below is what will show that happening -
' watch for accepted PDFs just above 100 KB.
'
' Size is the test. A genuine results page smaller than this - a search
' that found little - is taken as blocked too: retried, then flagged, and
' the Visible re-run lets the analyst keep it (v4.4). Google's "I'm not a
' robot" page is told from the other small pages by its title
' (PdfIsRobotCheck).
Private Const CAPTCHA_SIZE_HINT As Long = 102400      ' 100 KB as Explorer counts it

' Drift early-warning. An ACCEPTED PDF below this size is logged as
' LOW-MARGIN. Nothing is rejected on it - it only makes the gap between
' the two clusters visible, so that the next time the CAPTCHA page grows
' it shows up in the log before it starts passing silently. The 80 KB
' threshold failed without a trace precisely because accepted sizes were
' never written anywhere.
'
' (There used to be a CAPTCHA_HARD_SIZE_HINT here, described as the
' human-solve threshold. Nothing referenced it - human-solve has always
' keyed off CAPTCHA_SIZE_HINT - so changing it did nothing. Removed so it
' cannot be mistaken for the setting that matters.)
Private Const CAPTCHA_WATCH_BYTES As Long = 140000

' (Content detection - a --dump-dom probe of each small page, v4.1 - was
' removed in v4.5. It had been off since Aug 2026: it launched an extra
' headless Edge per small PDF, and every Edge launch from Excel trips the
' VDI's "blocked by your administrator" ASR popup.)

Private USE_HEADLESS As Boolean
Private Const TIMING_PROFILE As String = "FAST"         ' FAST | NORMAL | SLOW

' ---- Search mode (v3.5) ----
' Chosen once per run via PromptForSearchMode, right where the old
' non-English Yes/No prompt used to sit. Replaces that binary prompt
' entirely - Visible mode covers the "I need to see/translate the
' page" need that prompt existed for, so there's no separate
' question for it any more.
'   smFast      - headless, 2 workers, modest jitter. Quickest,
'                 same basic CAPTCHA exposure as v3.4.
'   smOptimised - headless, 2 workers, much wider jitter. Same
'                 fingerprint as Fast, far less bursty request
'                 pattern - trades run time for fewer CAPTCHA hits.
'   smVisible   - routes every task through the existing
'                 PrintSearchToPDF_Interactive engine (real, visible
'                 Edge windows, serial). No headless fingerprint at
'                 all. Slowest; needs hands off mouse/keyboard like
'                 the old non-English fallback did.
Private Enum OsintSearchMode
    smFast = 0
    smOptimised = 1
    smVisible = 2
End Enum
Private m_searchMode As OsintSearchMode

' Parallel dispatch. Two workers is the sweet spot on a 2-vCPU VDI -
' a third worker just fights the others for CPU and pushes tasks
' past the timeout.
Private Const MAX_PARALLEL As Long = 2
Private Const LAUNCH_STAGGER_SEC As Single = 0.3        ' breathing room between launches
Private Const POLL_INTERVAL_SEC As Single = 0.3         ' how often we check for a finished PDF
' Lowered from 75/90 (Aug 2026): logs show every real search finishes
' in 6-9s, so a task still empty at 35s is a hung CAPTCHA page, not a
' slow-but-valid one. Catching it sooner requeues / escalates it to the
' human-solve far quicker instead of burning 75-90s per hang.
' Lowered 35->20 / 45->30 after the spawn-reduction flags tightened render
' times (max render ~16s, edgeStart mostly <=9s). A launch with no file by
' 20s is now genuinely hung, so we catch the "NO FILE EVER" hangs 15s
' sooner instead of waiting out the old 35s.
Private Const TASK_TIMEOUT_SEC As Long = 20             ' kill a task that is clearly stuck
Private Const RETRY_TIMEOUT_SEC As Long = 30            ' give retries a little more rope

' CAPTCHA-specific retry tuning. A CAPTCHA/interstitial page is
' almost always much smaller than a real 100-result SERP, so a task
' whose PDF lands under CAPTCHA_SIZE_HINT is NEVER accepted under
' its expected filename. It either gets requeued with a growing
' backoff (so we don't immediately re-trip the same block), or -
' once every attempt is burned - gets flagged for a human instead
' of quietly being counted as a clean result.
Private Const CAPTCHA_MAX_ATTEMPTS_MAIN As Long = 8     ' total tries in the main pass
Private Const CAPTCHA_MAX_ATTEMPTS_RESCUE As Long = 3   ' extra tries in the rescue pass
' A small page that ISN'T Google's "I'm not a robot" page, by its title
' (v4.5) - "Verifying your request", a search that found little - comes back
' the same on every retry, so it gets this many retries (3 tries in all),
' is left out of the rescue pass and doesn't count toward the circuit-
' breaker. The Visible re-run at the end of the run picks it up. The robot
' page keeps CAPTCHA_MAX_ATTEMPTS_MAIN / _RESCUE, the backoff, the
' circuit-breaker and the solve windows.
Private Const SMALL_PAGE_RETRIES As Long = 2
Private Const CAPTCHA_BACKOFF_BASE_SEC As Single = 5    ' first retry waits ~5s
Private Const CAPTCHA_BACKOFF_MAX_SEC As Single = 45    ' backoff never grows past this
Private Const CAPTCHA_FLAG_SUFFIX As String = "_CAPTCHA_UNRESOLVED"

' ---- Global CAPTCHA circuit-breaker (v3.8) ----
' The per-task backoff above only delays the ONE task that got
' blocked - the pool immediately fills that worker with a different
' task and keeps firing at full rate. So the moment Google starts
' rate-limiting us, we respond by continuing to hammer it, which
' deepens the block and turns a brief throttle into a batch-wide
' failure. That is the single worst behaviour left in the dispatcher.
'
' This adds a pool-wide brake: once THRESHOLD blocks land inside
' WINDOW seconds, ALL launching stops for PAUSE_SEC so the rate
' limit can decay, then resumes. In-flight tasks are left alone.
' Costs wall-clock on a bad batch; on a good batch it never fires.
Private Const CAPTCHA_CIRCUIT_ENABLED As Boolean = True
Private Const CAPTCHA_CIRCUIT_THRESHOLD As Long = 3      ' blocks needed to trip
Private Const CAPTCHA_CIRCUIT_WINDOW_SEC As Long = 120   ' ...within this window
Private Const CAPTCHA_CIRCUIT_PAUSE_SEC As Long = 180    ' ...pauses the pool this long
Private Const CAPTCHA_CIRCUIT_MAX_TRIPS As Long = 4      ' give up after this many trips

' ---- Human-in-the-loop CAPTCHA solve (v4.0) ----
' Instead of the blind timed pause above, when a CAPTCHA is hit the
' tool can PAUSE, open a visible Edge window on each worker's profile
' (so the challenge shows), let the analyst click "I'm not a robot",
' and then resume the headless searches - which now reuse the
' exemption cookie the solve just stored in each profile. Applies to
' ALL headless modes (Fast and Optimised). Triggers on the FIRST
' CAPTCHA, with a cooldown so a just-solved profile gets a chance to
' run before it can prompt again.
Private Const CAPTCHA_HUMAN_SOLVE_ENABLED As Boolean = True
Private Const HUMAN_SOLVE_COOLDOWN_SEC As Long = 30      ' min gap between solve prompts
' After the analyst's OK, how long the solve windows get to close
' normally before what is left is ended by force. Edge writes its
' cookies (the privacy page accepted, a solved CAPTCHA) to the profile
' when it closes normally, and otherwise only every 30 seconds - the old
' fixed 3s wait and forced close (HUMAN_SOLVE_FLUSH_SEC) lost anything
' done in the windows less than 30s before it.
Private Const SOLVE_CLOSE_WAIT_SEC As Long = 35
' The solve windows (v4.10): how long the headless Edge just ended gets to
' be gone before they open - an Edge started on a profile whose last Edge
' is still exiting opens no window - and how long each window gets to show
' before a missing one is opened once more.
Private Const SOLVE_PROFILE_FREE_SEC As Long = 8
Private Const SOLVE_WINDOW_WAIT_SEC As Long = 12
' The "I'm not a robot" windows are read by their titles before the analyst
' is asked anything (v4.11, ReadRobotWindows): for up to SOLVE_READ_SEC, and
' a title that is an address - the robot page's, or a page still loading -
' counts as the check once it has held SOLVE_CHECK_TITLE_SEC. A Visible
' search's window is read the same way before it is printed (VisibleTitleCheck).
Private Const SOLVE_READ_SEC As Long = 15
Private Const SOLVE_CHECK_TITLE_SEC As Long = 5
' Don't disrupt the analyst on the FIRST CAPTCHA - a lot of them clear
' on a plain retry (fresh Edge/cookies). Only arm the visible solve
' window once a task has already been retried this many times and is
' STILL blocked. In Fast mode the between-retry backoff is 0s, so with
' 2 retries the window opens after ~2 renders (~10-15s) on a genuinely
' stuck search, not on the first transient hit.
Private Const HUMAN_SOLVE_RETRY_THRESHOLD As Long = 2    ' retries before opening solve tabs
' Google's "I'm not a robot" page (v4.4). A CAPTCHA-size page opens the
' solve windows only when its PDF is that page (PdfIsRobotCheck, by its
' title); any other small page - "Verifying your request", a search that
' found little, a page caught mid-load - opened them for nothing, with no
' check in them. False = no mid-run windows for it either: a blocked search
' is retried, then offered for the Visible re-run at the end of the run.
' The privacy-page windows are not affected.
Private Const ROBOT_SOLVE_WINDOWS_ENABLED As Boolean = True

' ---- Google's privacy page (v4.2) ----
' Where Google counts the VDI's traffic as needing cookie consent, a
' search from a profile without Google's consent cookie comes back as its
' privacy page, "Before you continue to Google", laid over the results.
' Printed, that page is about as big as a real results page, so the size
' checks above pass it and it was being saved as the result.
'
' It is recognised from what Edge writes into the PDF as plain text: the
' page title ("Before you continue..." is the privacy page itself; a
' results page is "<search> - Google Search") and every link ("/URI
' (https://...)"): the privacy page's links go to consent.google.com
' ("More options") and carry utm_source=ucb...; a results page has
' neither. Reading the PDF back costs no extra Edge launch - each launch
' from Excel trips the VDI's ASR popup, so the check never adds one.
'
' It checks itself as it goes, nothing to run by hand:
'   - the cookie warm-up page each run already prints (google.com) is
'     read too, so a profile that hasn't accepted the page gets the
'     solve windows before the first search, not after it;
'   - a PDF with both the title and the links shows the links do mark
'     the privacy page (m_linksConfirmed);
'   - when the solve windows open for link matches alone and that hasn't
'     happened yet, their prompt asks whether the page showed: Yes keeps
'     the check as it is; No takes a link match alone as results for the
'     rest of that run (m_linksRefuted) - the title still counts.
' Alt+F8 > CheckSearchPdfsForPrivacyPage (optional) shows what it finds
' in a case folder already on disk.
Private Const CONSENT_FLAG_SUFFIX As String = "_CONSENT_UNRESOLVED"
' False = searches no longer check their PDFs for the privacy page (they
' are judged by size alone, as before v4.2). CheckSearchPdfsForPrivacyPage
' still works either way.
Private Const CONSENT_DETECT_ENABLED As Boolean = True
' Solve windows opened per run for the privacy page. Accepting it there
' is kept in the worker profiles, so one is normally enough; the second
' covers a window that was missed. If the page still comes back after
' that, the profiles are not keeping it and the searches it hits are
' flagged instead.
Private Const CONSENT_MAX_SOLVES As Long = 2
' Retries of a search that showed the privacy page once no more solve
' windows will be opened for it this run.
Private Const CONSENT_PLAIN_RETRIES As Long = 1
' Google adds ucbcb=1 to the search it sends a browser back to from its
' consent page, so the page isn't shown again in a loop. Sent on every
' search, it may keep the page from appearing for a profile without the
' cookie at all. False = plain search URLs, as before.
Private Const CONSENT_SKIP_PARAM_ENABLED As Boolean = True
' Before a worker starts its next search, the Edge that ran its last one
' on the same profile should have exited: a second Edge started on a
' profile still in use can end without a PDF or without the profile's
' cookies. Waited for at most this long, then the old one is ended.
Private Const PROFILE_RELEASE_WAIT_SEC As Long = 4

' Cookie warm-up: before the real headless batch, each worker's Edge
' profile prints a plain google.com homepage (not a search), headless, so
' it picks up Google's session cookies (NID, consent, etc.) instead of
' showing up to the headless searches with a bare, cookie-less profile.
' This is a mitigation, not a guarantee - it stacks with the CAPTCHA
' backoff logic above, it doesn't replace it. False = a blank page instead
' (the profile is still made ready, without visiting Google).
Private Const WARM_PROFILE_COOKIES_ENABLED As Boolean = True
' v4.5: the warm-up starts at the prompt, and the first search waits until
' each page is printed and its Edge has closed - at most this long from the
' start (it was a fixed 8 seconds, then up to 15 in all). The page is also
' checked for Google's privacy page (v4.2); one not there by then isn't.
Private Const WARM_CHECK_MAX_SEC As Long = 20

' Random inter-launch delay: after a worker finishes one search, it
' waits a random few seconds before grabbing its next one instead of
' firing back-to-back the instant a task completes. This staggers
' each worker's OWN request cadence over time - it does NOT delay
' the two workers' initial simultaneous start against each other,
' so parallelism is unaffected. Additive to, not a replacement for,
' the CAPTCHA backoff and cookie warm-up above.
'
' v3.5: the jitter window is now per-search-mode instead of one
' fixed pair of constants. MAX_PARALLEL stays at 2 workers in both
' Fast and Optimised - only how long each worker waits between its
' own tasks changes. Fast is tuned for throughput and accepts a
' higher CAPTCHA rate; Optimised trades run time for a much less
' bursty request pattern. If Fast is getting blocked too often,
' that's the signal to run Optimised rather than to widen Fast.
Private Const RANDOM_LAUNCH_DELAY_ENABLED As Boolean = True
' v3.9: Fast is stripped for speed - the circuit-breaker and the retry
' backoff are OFF for it (see m_protectionsOn); the cookie warm-up runs in
' every headless mode (it also checks for Google's privacy page). Fastest,
' highest CAPTCHA risk. Optimised is a 2-6s gap WITH the protections on.
' Use Optimised when the IP is getting challenged; use Fast when it isn't
' and you just want speed.
' Fast was 0-0 (zero jitter). That fired launches back-to-back, which on a
' 2-vCPU VDI let Edge child processes pile up faster than they self-exit,
' starving the CPU and causing "NO FILE EVER" launch hangs (each costing a
' full task-timeout). A small 2-3s gap - like the old fast build had - paces
' launches just enough for Edge to self-clean between them, which is a NET
' speed-up because it avoids the hangs.
Private Const FAST_LAUNCH_DELAY_MIN_SEC As Single = 2
Private Const FAST_LAUNCH_DELAY_MAX_SEC As Single = 3
Private Const OPTIMISED_LAUNCH_DELAY_MIN_SEC As Single = 2
Private Const OPTIMISED_LAUNCH_DELAY_MAX_SEC As Single = 6

' Reap orphan Edge processes every Nth completed task instead of after every
' single one. The per-task WMI kill costs ~1-2s and blocks the (single-thread)
' dispatcher - doing it every task added ~40-55s of pure overhead to a run.
' With the launch pacing above letting Edge self-clean, a periodic sweep is
' enough to contain the pileup. Stuck tasks are still reaped immediately on
' timeout, regardless of this counter.
Private Const REAP_EVERY_N_TASKS As Long = 3

' Set once per run by ApplySearchMode; SetWorkerCooldown reads these
' instead of a fixed const pair.
Private m_launchDelayMinSec As Single
Private m_launchDelayMaxSec As Single

' v3.9 master toggle for the anti-CAPTCHA barricades, set per mode by
' ApplySearchMode. True (Optimised/Visible) = circuit-breaker and retry
' backoff active. False (Fast) = both off, for speed. (The cookie warm-up
' runs in every headless mode.)
Private m_protectionsOn As Boolean

' Leave the drive alone if it is running out of space.
Private Const DISK_ABORT_GB As Double = 2
Private Const DISK_WARN_GB As Double = 5

' While the macro runs we briefly drop the priority of the usual CPU
' hogs (Teams, Outlook, OneDrive) so Edge gets a cleaner run at the
' 2 vCPUs. Flip to False if it ever causes trouble on a given VDI.
Private Const TUNE_BACKGROUND_PRIORITIES As Boolean = True

' Shared tracker path/name come from modConfig (single source of
' truth) - TrackerFile() for the full path, TrackerFileName() for
' the "is it already open?" check.

' Module state. bAbort is flipped to True when the user presses ESC
' or any branch wants to unwind cleanly.
Private bAbort As Boolean

Private m_origCalc As XlCalculation
Private m_origScreenUpdate As Boolean
Private m_origEvents As Boolean
Private m_origAlerts As Boolean
Private m_origCursor As XlMousePointer
Private m_origPrintComm As Boolean
Private m_runtimeApplied As Boolean

' PIDs of processes we temporarily knocked down to BelowNormal, so
' we know which ones to lift back to Normal at the end of the run.
Private m_tunedPids As Collection

' How many searches, across the whole run, ended up permanently
' CAPTCHA-blocked even after every retry. Reset per-run in
' RunSearchBatch; read back by the caller for the summary/audit.
Private m_captchaFlaggedCount As Long

' Circuit-breaker state. All reset per-run in RunSearchBatch.
'   m_captchaWindowStart  - start of the current counting window
'   m_captchaHitsInWindow - blocks seen since that window opened
'   m_globalPauseUntil    - no worker may launch before this time
'   m_circuitTripCount    - how many times we've tripped this run
Private m_captchaWindowStart As Date
Private m_captchaHitsInWindow As Long
Private m_globalPauseUntil As Date
Private m_circuitTripCount As Long

' Human-solve state (v4.0).
'   m_humanSolvePending - a CAPTCHA hit; do the solve at the next
'                         dispatch cycle boundary.
'   m_lastHumanSolve    - when we last prompted, for the cooldown.
'   m_robotWindowsOff   - no more "I'm not a robot" solve windows this
'                         run (v4.10): the analyst saw them go straight to
'                         Google's results.
Private m_humanSolvePending As Boolean
Private m_lastHumanSolve As Date
Private m_robotWindowsOff As Boolean

' Privacy-page state (v4.2), reset at the start of each run.
'   m_solveForConsent  - the pending solve is for the privacy page.
'   m_consentSolves    - privacy-page solve windows opened this run.
'   m_consentHits      - search results that came back as the page.
'   m_consentSearches  - which searches ("entity - search"), for the
'                        summary.
'   m_edgeDropsCookies - an Edge policy throws cookies away (see
'                        LogEdgeCookiePolicies), so nothing done in the
'                        windows can be kept.
Private m_solveForConsent As Boolean
Private m_consentSolves As Long
Private m_consentHits As Long
Private m_consentSearches As Collection
Private m_edgeDropsCookies As Boolean
'   m_linksConfirmed   - this run, a PDF titled as the privacy page also
'                        carried its links, or the analyst said the page
'                        showed: a link match is the privacy page.
'   m_linksRefuted     - the analyst said the page didn't show when the
'                        windows opened for link matches alone: for the
'                        rest of this run a link match alone is results.
'   m_solveSawTitle    - a match behind the pending solve had the title.
Private m_linksConfirmed As Boolean
Private m_linksRefuted As Boolean
Private m_solveSawTitle As Boolean

' Google's "Verifying your request" page (v4.3): Google holds the results
' back behind a Continue button that a person has to click, so a headless
' search prints the page instead - far smaller than results, so it is taken
' as a CAPTCHA.
'   m_solveURL           - the search behind the pending solve; the solve
'                          windows open it, on the profile Google stopped,
'                          so the check shows there (v4.4: they open for the
'                          "I'm not a robot" page only). Never logged: it
'                          holds the names searched.
'   m_postSolveOn        - a solve window has run this run: the headless
'                          results after it are counted (LogPostSolveTally)
'   m_postSolveDone      - to show whether a solve carries over to the
'   m_postSolveSmall       searches: results since, and how many were small.
'   m_visibleCheckDeclined - the analyst chose to stop being asked to clear
'                          the page in Visible mode, for the rest of the run.
Private m_solveURL As String
Private m_postSolveOn As Boolean
Private m_postSolveDone As Long
Private m_postSolveSmall As Long
Private m_visibleCheckDeclined As Boolean
' Small pages - or, since v4.9, ones with no results page in them - the
' analyst kept as the result in Visible mode (v4.4): Google found little or
' nothing for the search. Keyed by lower-case path, this run only;
' TaskHasGoodResult and the final sweep take them as results.
Private m_smallAccepted As Collection
' Searches flagged this run as a small page that isn't the robot page
' (v4.5), by lower-case path: the rescue pass leaves them for the Visible
' re-run.
Private m_smallFlagged As Collection

' The Edge warm-up (v4.5, see PrewarmEdgeProfiles):
'   m_warmStarted - started this run and not finished yet
'   m_warmStartT  - when it started (a Timer value)
'   m_warmFired   - the worker profiles it started on
'   m_warmGoogle  - it prints Google's homepage (False: a blank page)
Private m_warmStarted As Boolean
Private m_warmStartT As Single
Private m_warmFired(0 To MAX_PARALLEL - 1) As Boolean
Private m_warmGoogle As Boolean

' The Edge to launch, looked up once per run (v4.5).
Private m_edgePath As String

' PDF Merge for every entity at once (v4.12): the Backend_Settings cell that
' holds the OSDD Merge All flow's Run URL, the order each entity's PDFs go in
' (highest search number first, as the one-entity merge sorts them), and
' PdfMergeOneEntity's switch for one click of the one-entity merge.
Private Const MERGE_ALL_URL_CELL As String = "B5"
Private Const MERGE_ALL_HIGHEST_FIRST As Boolean = True
Private m_mergeOneEntity As Boolean

' The ECM import watcher (EcmWatchTick): when its next check is due, and
' whether an import is running.
Private mEcmNextTick As Date
Private mEcmBusy As Boolean
' The clipboard as last looked at (its sequence number), the case last
' imported from the floater ("ECM|sent at"), and whether one is being imported.
Private mEcmClipSeq As Long
Private mEcmLastAuto As String
Private mEcmAutoImporting As Boolean

' Entry point. Wire this up to your macro button.
Sub SearchAndSavePDF_Direct()

On Error GoTo ErrorHandler

' Start every run with a fresh debug log so the tail is always this session.
On Error Resume Next
Kill Environ("TEMP") & "\osint_debug.log"
On Error GoTo ErrorHandler
LogStep "=== Macro started (v" & TOOL_VERSION & ") ==="

' Self-heal entry guard. If the previous run died before its
' AutoRestoreRuntime fired (VBE Reset, "End" on a runtime error,
' Excel killed mid-batch), Excel is still in our muted mode. We
' recover here before doing anything else. No-op if state is clean.
ForceClearStaleOSINTState

' Privacy-page tallies cover the whole run, the Visible rescue included.
m_solveForConsent = False
m_consentSolves = 0
m_consentHits = 0
m_edgeDropsCookies = False
m_linksConfirmed = False
m_linksRefuted = False
m_solveSawTitle = False
Set m_consentSearches = New Collection
' And the "Verifying your request" state (v4.3).
m_solveURL = ""
m_postSolveOn = False
m_postSolveDone = 0
m_postSolveSmall = 0
m_visibleCheckDeclined = False
m_robotWindowsOff = False
Set m_smallAccepted = New Collection
' The Edge warm-up and the Edge path (v4.5).
m_warmStarted = False
Erase m_warmFired
m_edgePath = ""

' ---- Declarations ----
Dim ws As Worksheet, masterWs As Worksheet
Dim WshShell As Object, FSO As Object
Dim masterWb As Workbook, wb As Workbook

Dim i As Long, fileCounter As Long, totalCPs As Long
Dim entityCount As Long, actualSearchCount As Long
Dim cpLoopPosition As Long, hdrIdx As Long
Dim mRow As Long
Dim wasAlreadyOpen As Boolean, headersOK As Boolean

Dim ecmCase As String, AlertID As String
Dim CustName As String, custAddr As String
Dim custNameNegNews As String
Dim cpName As String, cpAddr As String
Dim cpNameNegNews(CP_FIRST_ROW To CP_LAST_ROW) As String
' Additional addresses, telephones and emails per entity, and the other
' parties named in the narrative (see QueueEntitySearches).
Dim custExtraAddrs As Collection, custPhones As Collection, custEmails As Collection
Dim cpExtraAddrs(CP_FIRST_ROW To CP_LAST_ROW) As Collection, cpPhones(CP_FIRST_ROW To CP_LAST_ROW) As Collection
Dim cpEmails(CP_FIRST_ROW To CP_LAST_ROW) As Collection

Dim baseFileName As String, desktopPath As String
Dim caseFolderPath As String, mainFolderPath As String
Dim negWords As String
Dim userProfile As String
Dim custLabel As String, cpLabel As String

Dim StartTime As Date
Dim ElapsedSeconds As Long, Minutes As Long, Seconds As Long
Dim timeString As String


Dim expectedHeaders As Variant, headerMsg As String
Dim spSyncStatus As String      ' "OK" / "FAILED: ..." / "SKIPPED"
Dim allTasks As Collection

'--------------------------------------------------------------
' INITIALIZATION
'--------------------------------------------------------------
bAbort = False
Set custExtraAddrs = New Collection
Set custPhones = New Collection
Set custEmails = New Collection
wasAlreadyOpen = False
totalCPs = 0
spSyncStatus = "SKIPPED"
actualSearchCount = 0

If Not SheetExists(ThisWorkbook, "Sheet1") Then
MsgBox "Required sheet 'Sheet1' is missing. Please use the original template.", _
vbCritical, "Template Error"
Exit Sub
End If
Set ws = ThisWorkbook.Sheets("Sheet1")

Set WshShell = CreateObject("WScript.Shell")
Set FSO = CreateObject("Scripting.FileSystemObject")

' Figure out where this machine keeps its Desktop - it might be
' under the OneDrive-synced profile or the plain local one.
userProfile = Environ("USERPROFILE")
If FSO.FolderExists(userProfile & "\OneDrive - Community Federal Savings Bank\Desktop") Then
desktopPath = userProfile & "\OneDrive - Community Federal Savings Bank\Desktop"
Else
desktopPath = userProfile & "\Desktop"
End If

ecmCase = SanitizeFileNamePart(Trim(CStr(ws.Range("J9").Value)))
AlertID = SanitizeFileNamePart(Trim(CStr(ws.Range("J10").Value)))
CustName = SanitizeFileNamePart(Trim(CStr(ws.Range("J13").Value)))
custAddr = SanitizeFileNamePart(Trim(CStr(ws.Range("J14").Value)))

If CustName = "" And Application.CountA(ws.Range("J" & CP_FIRST_ROW & ":J" & CP_LAST_ROW)) = 0 Then
MsgBox "I don't see a Customer Name or any Counterparties to search. " & _
"Please fill them in first!", vbExclamation, "Nothing to Search"
Exit Sub
End If

If ecmCase = "" Then
MsgBox "I don't see an ECM Case ID in cell J9. Please enter it before running.", _
vbExclamation, "Missing Case ID"
Exit Sub
End If

' Negative-news terms, word for word as the procedure's negative-news
' string. Google ignores the commas and the * / ? endings in the part after
' "terror", so it reads those words as all required rather than as
' alternatives - kept exactly as the procedure writes it.
negWords = " AND (arrest OR corruption OR sentencing OR money laundering OR AML " & _
"OR launder OR embezzle OR evas OR evad OR crime OR corrupt OR bribe OR " & _
"theft OR extort OR drug OR traffic OR trafficking OR felony OR sanction " & _
"OR counterfeit OR terror OR investigat*, indict*, charge?, court, lawsuit, " & _
"judgment, fines, penalties, regulat*, fraud, scam, incarcerat*)"

' "<ECM>_<Alert>", the start of every search file's name (OsddBaseName - the
' PDF Merge for every entity looks for the same start).
baseFileName = OsddBaseName(ecmCase, AlertID)

caseFolderPath = desktopPath & "\" & ecmCase
If Not FSO.FolderExists(caseFolderPath) Then FSO.CreateFolder caseFolderPath

mainFolderPath = caseFolderPath & "\OSDD Searches"
If Not FSO.FolderExists(mainFolderPath) Then FSO.CreateFolder mainFolderPath

totalCPs = Application.CountA(ws.Range("J" & CP_FIRST_ROW & ":J" & CP_LAST_ROW))

' Ask which search mode to run this batch under (v3.5). Replaces
' the old binary non-English Yes/No prompt - Visible mode below
' covers that need directly (real windows are inherently readable/
' translatable), so there's no separate question for it any more.
LogStep "STEP 2: before search-mode prompt"
Application.StatusBar = "OSINT: Waiting for search mode selection..."
If Not PromptForSearchMode() Then Exit Sub   ' user cancelled - abort the run
LogStep "STEP 2: search-mode prompt returned mode=" & modeName(m_searchMode) & _
" (USE_HEADLESS=" & CStr(USE_HEADLESS) & ")"

' Kick off DNS/TLS warmup early so the handshake is already
' done by the time the user is through the prompts.
LogStep "STEP 2: before AutoPrewarmDNS"
AutoPrewarmDNS
LogStep "STEP 2: after AutoPrewarmDNS"

' Edge warm-up (v4.5): each worker profile prints Google's homepage,
' headless, while the analyst is still answering prompts - cookies, first-
' run cost and the privacy-page check (see PrewarmEdgeProfiles);
' WarmEdgeProfileCookies finishes it just before the first search.
' Worker windows left open (the Profile Warm-Up ones, say) are closed
' normally first, so the privacy page accepted in them is saved to the
' profile instead of being lost when they're ended by force. Then log the
' Edge policies that decide whether cookies are kept at all.
If USE_HEADLESS Then
CloseWorkerBrowsers 15, 3, "START"
LogEdgeCookiePolicies
End If

LogStep "STEP 2: before PrewarmEdgeProfiles"
PrewarmEdgeProfiles
LogStep "STEP 2: after PrewarmEdgeProfiles"

' The analyst's OSDD inputs, per the Operating Manual's external research
' steps (4.7), are beside the entities on Sheet1 (see StyleOsddInputs): the
' Negative News name, any additional addresses and telephones / emails
' per entity.
If CustName <> "" Then
ReadOsddInputs ws, OSDD_CUST_ROW, CustName, custAddr, _
custNameNegNews, custExtraAddrs, custPhones, custEmails
End If
For i = CP_FIRST_ROW To CP_LAST_ROW
cpName = SanitizeFileNamePart(Trim(CStr(ws.Range("J" & i).Value)))
cpAddr = SanitizeFileNamePart(Trim(CStr(ws.Range("T" & i).Value)))
Set cpExtraAddrs(i) = New Collection
Set cpPhones(i) = New Collection
Set cpEmails(i) = New Collection
If cpName <> "" Then
ReadOsddInputs ws, i, cpName, cpAddr, _
cpNameNegNews(i), cpExtraAddrs(i), cpPhones(i), cpEmails(i)
End If
Next i
LogStep "STEP 3: OSDD inputs read from Sheet1"

LogStep "STEP 3: before Starting Searches MsgBox"
Application.StatusBar = "OSINT: Waiting for Starting-Searches confirmation..."
Dim startMsg As String
startMsg = "I'm going to run the searches now! Please keep your hands off the mouse " & _
"and keyboard so I don't get interrupted." & vbCrLf & vbCrLf & _
"(If things go wrong, just hold down the ESC key for 2 seconds to stop me)."
' v4.11: in Visible mode the tool stops on Google's check by itself - before
' printing when Edge's window title shows it, else once the saved page shows
' it - with the page left open (PrintSearchToPDF_Interactive). Nothing for
' the analyst to watch for.
If Not USE_HEADLESS Then startMsg = startMsg & vbCrLf & vbCrLf & _
"Visible mode: if Google shows a check ('Verifying your request', 'I'm not a " & _
"robot' or its privacy page), leave it - no need to watch for it. I'll stop with " & _
"a beep and a box, with the page left open in Edge, and you clear it then."
TopMostMsgBox startMsg, "Starting Searches", MB_OK Or MB_ICONINFO
LogStep "STEP 3: Starting Searches MsgBox dismissed -> proceeding to searches"

' Bail out if the drive is dangerously full, then flip Excel into
' its fast-mode (calc manual, no screen update, etc.).
If Not CheckDiskSpace() Then Exit Sub

AutoPrepareRuntime
StartTime = Now
LogStep "SEARCH PHASE start - total entities to process: " & _
(IIf(CustName <> "", 1, 0) + totalCPs)

' Build one flat queue for the customer + every counterparty + other
' parties. Keeping all tasks in a single pool means the workers never sit
' idle waiting for the next entity's batch to start. See
' QueueEntitySearches for the searches each one gets.
Set allTasks = New Collection
Application.StatusBar = "OSINT: Queueing searches..."

' ---- Customer tasks ----
If CustName <> "" Then
custLabel = "Customer (" & CustName & ")"
QueueEntitySearches allTasks, mainFolderPath, baseFileName & "_Customer_", custLabel, _
CustName, custNameNegNews, negWords, custAddr, custExtraAddrs, custPhones, custEmails
End If

' ---- Counterparty tasks (appended to same queue) ----
cpLoopPosition = 0
For i = CP_FIRST_ROW To CP_LAST_ROW
cpName = SanitizeFileNamePart(Trim(CStr(ws.Range("J" & i).Value)))
cpAddr = SanitizeFileNamePart(Trim(CStr(ws.Range("T" & i).Value)))
If cpName <> "" Then
cpLoopPosition = cpLoopPosition + 1
cpLabel = "CP " & cpLoopPosition & " of " & totalCPs & " (" & cpName & ")"
QueueEntitySearches allTasks, mainFolderPath, baseFileName & "_CP" & (i - 17) & "_", cpLabel, _
cpName, cpNameNegNews(i), negWords, cpAddr, cpExtraAddrs(i), cpPhones(i), cpEmails(i)
End If
Next i

' Search terms and the full URL of every search, beside the PDFs - the
' documentation the Operating Manual asks for.
WriteSearchLog allTasks, mainFolderPath & "\" & baseFileName & "_OSDD Search Log.csv"

' Files an earlier version saved under the old search names take the
' checklist's names first (v4.8), so the gap-fill below finds them.
RenameOldSearchFiles allTasks

' ---- Gap-fill: offer to run ONLY what's missing/failed ----
' Only asked when the case folder already holds results from a
' previous attempt, so a first run is never interrupted by it.
If allTasks.count > 0 Then
Set allTasks = MaybeFilterToFailedOnly(allTasks)
If allTasks.count = 0 Then
AutoRestoreRuntime
MsgBox "Every search for this case already has a good result on disk - " & _
"there's nothing left to re-run.", vbInformation, "Nothing To Do"
GoTo CleanExit
End If
End If

' ---- Single dispatch across a shared worker pool ----
If allTasks.count > 0 Then
If USE_HEADLESS Then
Set allTasks = SortTasksHeaviestFirst(allTasks)
End If

Application.StatusBar = "OSINT: Queued " & allTasks.count & " searches - dispatching..."
LogStep "SEARCH PHASE - queued " & allTasks.count & " tasks across all entities (heaviest first)"
actualSearchCount = RunSearchBatch(allTasks, WshShell)
If bAbort Then GoTo AbortProcess

' ---- Fast-mode auto-rescue ----
' After a Fast run, offer to finish the CAPTCHA-blocked searches in
' Visible mode. Ones that succeed are saved under the normal name and
' their leftover _CAPTCHA_UNRESOLVED files are deleted automatically.
' v4.2: also offered after an Optimised run when searches are left on
' Google's privacy page - Visible mode prints from the analyst's own Edge
' profile, where that page has normally been accepted already.
' v4.3: offered after an Optimised run for ANY blocked search. Google's
' "Verifying your request" page wants a person to click Continue, which a
' headless search can't, so every retry prints the page again; in Visible
' mode the tool stops on it and asks the analyst to click Continue (see
' PrintSearchToPDF_Interactive).
If m_searchMode = smFast Or m_searchMode = smOptimised Then
Dim fastRescue As Collection
Set fastRescue = New Collection
Dim rt As Long, rescTask As Variant
For rt = 1 To allTasks.count
If Not TaskHasGoodResult(allTasks(rt)) Then fastRescue.Add allTasks(rt)
Next rt

If fastRescue.count > 0 Then
Dim rescueResp As Long
rescueResp = TopMostMsgBox( _
fastRescue.count & " search(es) didn't get a clean results page in " & modeName(m_searchMode) & _
" mode (Google's 'Verifying your request' page, its 'I'm not a robot' check, a page " & _
"with few or no results, or Google's privacy page) and were saved with a '" & _
CAPTCHA_FLAG_SUFFIX & "' or '" & CONSENT_FLAG_SUFFIX & "' tag." & vbCrLf & vbCrLf & _
"Re-run just those " & fastRescue.count & " now in VISIBLE mode?" & vbCrLf & vbCrLf & _
"Browser windows will open - keep your hands off the mouse and keyboard. If Google " & _
"shows a check ('Verifying your request' or 'I'm not a robot'), leave it: the tool " & _
"stops by itself with a beep and a box, with the page left open in Edge, and asks " & _
"you to clear it then (click Continue, or tick 'I'm not a robot'). Ones that " & _
"succeed are saved under the normal name and their flagged files are deleted.", _
"Finish Blocked Searches?", MB_YESNO Or MB_ICONQUESTION Or MB_TOPMOST)

If rescueResp = IDYES Then
USE_HEADLESS = False   ' visible/interactive path, for the rescue only
Application.StatusBar = "OSINT: finishing " & fastRescue.count & _
" blocked search(es) in Visible mode..."
LogStep "RESCUE (Fast->Visible): re-running " & fastRescue.count & " blocked search(es) visibly"

Dim rescuedOK As Long
rescuedOK = RunSearchBatch(fastRescue, WshShell)
If bAbort Then GoTo AbortProcess

' Delete the _CAPTCHA_UNRESOLVED sidecar ONLY for tasks whose visible
' re-run produced a genuinely full-size results page under the normal
' name. The old check was > MIN_PDF_SIZE_BYTES (5 KB), so a re-run that
' hit the SAME CAPTCHA (~71 KB) still counted as "rescued" and had its
' flag deleted - leaving a block page sitting under a clean name. Must
' match TaskHasGoodResult's bar: at least CAPTCHA_SIZE_HINT.
Dim cleaned As Long, spRes As String, fpRes As String, rescGood As Boolean
For rt = 1 To fastRescue.count
rescTask = fastRescue(rt)
spRes = CStr(rescTask(1))
On Error Resume Next
' v4.2: TaskHasGoodResult, so a re-run that printed Google's privacy
' page (full size) doesn't clear the flags either.
rescGood = False
rescGood = TaskHasGoodResult(rescTask)
If rescGood Then
fpRes = FlagPathWithSuffix(spRes, CAPTCHA_FLAG_SUFFIX)
If Dir(fpRes) <> "" Then
Kill fpRes
cleaned = cleaned + 1
End If
fpRes = FlagPathWithSuffix(spRes, CONSENT_FLAG_SUFFIX)
If Dir(fpRes) <> "" Then
Kill fpRes
cleaned = cleaned + 1
End If
End If
On Error GoTo ErrorHandler
Next rt

actualSearchCount = actualSearchCount + rescuedOK

' Recount what's STILL unresolved so the summary is accurate.
m_captchaFlaggedCount = 0
For rt = 1 To allTasks.count
If Not TaskHasGoodResult(allTasks(rt)) Then _
m_captchaFlaggedCount = m_captchaFlaggedCount + 1
Next rt

LogStep "RESCUE (Fast->Visible): " & rescuedOK & " saved, " & cleaned & _
" flagged file(s) deleted, " & m_captchaFlaggedCount & " still unresolved"
End If
End If
End If
End If

' -------- Final CAPTCHA-size safety sweep --------
' Guarantee, no matter what: a CAPTCHA-size PDF is never left sitting
' under a clean name. Whatever route produced it - a rescue that cleared
' the flag, anything - any expected output still under CAPTCHA_SIZE_HINT
' (and not kept by the analyst in Visible mode) gets the _CAPTCHA_UNRESOLVED
' suffix here, so a 71 KB block page can't pass as a real result - nor,
' since v4.9, a full-size page with no Google results page in it.
If Not allTasks Is Nothing Then
Dim swT As Long, swTask As Variant, swSave As String, swFlag As String, swept As Long, unflagged As Long
Dim swCFlag As String, swConsent As Boolean, sweptConsent As Long, swCheck As Boolean
For swT = 1 To allTasks.count
swTask = allTasks(swT)
swSave = CStr(swTask(1))
swFlag = FlagPathWithSuffix(swSave, CAPTCHA_FLAG_SUFFIX)
swCFlag = FlagPathWithSuffix(swSave, CONSENT_FLAG_SUFFIX)
On Error Resume Next
If Dir(swSave) <> "" Then
' Google's privacy page is as big as a results page, so it is read
' for (v4.2) - worked out first, so an error can't land in a branch.
swConsent = False
swConsent = PdfIsConsentPage(swSave)
' A full-size page with no Google results page in it is flagged too (v4.9).
swCheck = False
If Not swConsent Then swCheck = PdfIsCheckPage(swSave)
If (FileLen(swSave) < CAPTCHA_SIZE_HINT Or swCheck) And Not SmallResultAccepted(swSave) Then
' Small/blocked page left under a clean name -> flag it (unless the
' analyst kept it as the result in Visible mode this run, v4.4).
If Dir(swFlag) <> "" Then Kill swFlag   ' replace any stale flag file
Name swSave As swFlag
swept = swept + 1
ElseIf swConsent Then
' Google's privacy page left under a clean name -> flag it as that.
If Dir(swCFlag) <> "" Then Kill swCFlag
Name swSave As swCFlag
sweptConsent = sweptConsent + 1
Else
' Full-size clean result present -> remove any leftover flag
' sidecar so this search isn't reported both saved AND unresolved.
If Dir(swFlag) <> "" Then
Kill swFlag
unflagged = unflagged + 1
End If
If Dir(swCFlag) <> "" Then
Kill swCFlag
unflagged = unflagged + 1
End If
End If
End If
On Error GoTo ErrorHandler
Next swT
If swept > 0 Or sweptConsent > 0 Or unflagged > 0 Then LogStep "SAFETY SWEEP: flagged " & swept & _
" small or check-page file(s) and " & sweptConsent & " privacy page(s) under a clean name; cleared " & _
unflagged & " stale flag(s) where a clean full-size result exists"
End If

' Final authoritative unresolved count - after the rescue AND the sweep,
' so the summary dialog matches what's actually on disk (a search that
' succeeded on a late/retry write is no longer counted as blocked).
If Not allTasks Is Nothing Then
m_captchaFlaggedCount = 0
Dim fcT As Long
For fcT = 1 To allTasks.count
If Not TaskHasGoodResult(allTasks(fcT)) Then _
m_captchaFlaggedCount = m_captchaFlaggedCount + 1
Next fcT
End If

' Elapsed time - using DateDiff instead of subtraction so a run
' that straddles midnight doesn't come out negative.
ElapsedSeconds = DateDiff("s", StartTime, Now)
Minutes = ElapsedSeconds \ 60
Seconds = ElapsedSeconds Mod 60
LogStep "SEARCH PHASE end - elapsed=" & ElapsedSeconds & "s, searches=" & actualSearchCount
If Minutes > 0 Then
timeString = Minutes & " minute(s) and " & Seconds & " second(s)"
Else
timeString = Seconds & " second(s)"
End If

entityCount = IIf(CustName <> "", 1, 0) + totalCPs
' actualSearchCount is the authoritative successful-PDF counter.
' We trust this over re-scanning the folder - OneDrive can lie
' about what's on disk while a sync is still in flight.

' Also append this run to the LOCAL "Audit_Log" sheet (the v3.4 OSINT
' run-summary log) - this is what re-activates that dormant tab. One row
' per OSDD run: entities / searches / time taken / tool version / CAPTCHA
' flagged. Best-effort and self-contained, so it never disrupts the run.
WriteLocalAuditLog ecmCase, entityCount, actualSearchCount, timeString, m_captchaFlaggedCount, _
IIf(ConsentSearchCount() > 0, "Google privacy page on " & ConsentSearchCount() & " search(es)", "None")

' Hand Excel back to the user. Folder open is deferred until
' after they dismiss the success dialog (analyst-requested UX).
AutoRestoreRuntime

' Push a row to the shared SharePoint tracker so the team can
' see this run. Failures here are non-fatal - the local audit
' log already has the authoritative record.
Application.StatusBar = "OSINT: Pushing run to SharePoint master tracker..."

For Each wb In Application.Workbooks
If StrComp(wb.Name, TrackerFileName(), vbTextCompare) = 0 Then
Set masterWb = wb
wasAlreadyOpen = True
Exit For
End If
Next wb

' The tracker opens in THIS Excel (hidden window), the same way the Export
' and Narrative pushes do it (Module14). It used to open in a separate
' hidden Excel, so every call here waited on another process: a slow
' SharePoint save raised "Excel is waiting for another application to
' complete an OLE action", then Err -2147418110 (call canceled) ended the
' run on an error after every PDF was already saved. The push is
' best-effort: a failure only sets spSyncStatus (logged below) and the run
' still finishes on the summary dialog.
On Error Resume Next
Dim trkEvents As Boolean, trkScreen As Boolean, trkAlerts As Boolean
trkEvents = Application.EnableEvents
trkScreen = Application.ScreenUpdating
trkAlerts = Application.DisplayAlerts
Application.EnableEvents = False      ' also skips the tracker's Workbook_Open
Application.ScreenUpdating = False
Application.DisplayAlerts = False

If masterWb Is Nothing Then
Err.Clear
Set masterWb = Application.Workbooks.Open(fileName:=TrackerFile(), UpdateLinks:=False)
If masterWb Is Nothing Then
spSyncStatus = "FAILED: " & IIf(Err.Number <> 0, _
"Err " & Err.Number & " - " & Err.Description, _
"open returned Nothing (offline, auth, or file renamed?)")
Else
masterWb.Windows(1).Visible = False
' One upload at close instead of an AutoSave upload per cell written.
masterWb.AutoSaveOn = False
End If
End If

If Not masterWb Is Nothing Then
If masterWb.ReadOnly Then
spSyncStatus = "FAILED: master tracker is read-only (another user has it open?)"
Else
Set masterWs = Nothing
Set masterWs = masterWb.Sheets("Sheet1")
If masterWs Is Nothing Then
spSyncStatus = "FAILED: tracker has no Sheet1"
Else
expectedHeaders = Array("Date & Time", "Analyst ID", "ECM Case ID", _
"Total Entities", "Total Searches", "Time Taken", "Tool Version")
headersOK = True
headerMsg = ""

For hdrIdx = LBound(expectedHeaders) To UBound(expectedHeaders)
If masterWs.Cells(1, hdrIdx + 1).Value <> expectedHeaders(hdrIdx) Then
headersOK = False
headerMsg = headerMsg & "- Col " & _
Split(masterWs.Cells(1, hdrIdx + 1).Address, "$")(1) & _
" expected '" & expectedHeaders(hdrIdx) & "' but found '" & _
masterWs.Cells(1, hdrIdx + 1).Value & "'" & vbCrLf
End If
Next hdrIdx

If headersOK Then
mRow = masterWs.Cells(masterWs.Rows.count, "A").End(xlUp).row + 1
masterWs.Cells(mRow, 1).Value = Now
masterWs.Cells(mRow, 2).Value = Environ("USERNAME")
masterWs.Cells(mRow, 3).Value = ecmCase
masterWs.Cells(mRow, 4).Value = entityCount
masterWs.Cells(mRow, 5).Value = actualSearchCount
masterWs.Cells(mRow, 6).Value = timeString
masterWs.Cells(mRow, 7).Value = TOOL_VERSION

Err.Clear
If wasAlreadyOpen Then
masterWb.Save
Else
' Unhide first - a workbook saved with a hidden window opens hidden
' for everyone after that.
masterWb.Windows(1).Visible = True
masterWb.Close SaveChanges:=True
End If
If Err.Number = 0 Then
spSyncStatus = "OK"
Else
spSyncStatus = "FAILED: save - Err " & Err.Number & " - " & Err.Description
End If
Else
spSyncStatus = "FAILED: header mismatch -" & vbCrLf & headerMsg
End If
End If
End If

' Anything short of a clean save leaves the tracker open here - close it
' unsaved so it can't linger hidden in the analyst's Excel.
If Not wasAlreadyOpen And spSyncStatus <> "OK" Then
masterWb.Close SaveChanges:=False
End If
End If

Application.DisplayAlerts = trkAlerts
Application.ScreenUpdating = trkScreen
Application.EnableEvents = trkEvents
LogStep "TRACKER push: " & Replace(spSyncStatus, vbCrLf, " ")
Err.Clear
On Error GoTo ErrorHandler

Application.StatusBar = False

'--------------------------------------------------------------
' STEP 11: Final summary dialog -> folder open on OK
'--------------------------------------------------------------
AppActivate Application.caption

Dim summary As String
summary = "All done! I saved " & actualSearchCount & " PDF(s) directly into:" & vbCrLf & _
"  " & ecmCase & "\OSDD Searches" & vbCrLf & vbCrLf & _
"Search mode: " & modeName(m_searchMode) & vbCrLf & _
"Total search time: " & timeString

' Searches still on Google's privacy page are reported on their own, by
' name (v4.2); the rest of the unresolved ones are the CAPTCHA kind.
Dim consentLeft As Collection
Set consentLeft = ConsentFlaggedSearches(allTasks)

If m_captchaFlaggedCount - consentLeft.count > 0 Then
summary = summary & vbCrLf & vbCrLf & _
"Heads up: " & (m_captchaFlaggedCount - consentLeft.count) & " search(es) kept getting a small " & _
"page instead of full results, even after repeated retries - Google's 'Verifying your " & _
"request' page (it needs a person to click Continue), its 'I'm not a robot' check, or a " & _
"search that found little. Those are saved with a '" & CAPTCHA_FLAG_SUFFIX & _
"' suffix instead of the normal filename so they can't be mistaken for a clean result. " & _
"To finish them, run the case again in Visible mode and re-run only the failed searches: " & _
"the tool stops on each one and asks you to clear the check, or to keep the page if " & _
"Google found little."
End If

If consentLeft.count > 0 Then
summary = summary & vbCrLf & vbCrLf & _
"Google's privacy page: " & consentLeft.count & " search(es) came back as Google's " & _
"'Before you continue to Google' page instead of results, saved with a '" & _
CONSENT_FLAG_SUFFIX & "' suffix:" & vbCrLf & ListLines(consentLeft, 5) & vbCrLf & ConsentAdvice()
ElseIf ConsentSearchCount() > 0 Then
summary = summary & vbCrLf & vbCrLf & _
"Google's privacy page came up on " & ConsentSearchCount() & " search(es); they were " & _
"re-run and are all saved normally:" & vbCrLf & ListLines(m_consentSearches, 5)
End If

' MsgBox cuts text past about 1024 characters; a longer summary goes
' through MessageBoxW, which doesn't.
If Len(summary) > 1000 Then
Dim summaryTitle As String
summaryTitle = "Success"
MessageBoxW 0, StrPtr(summary), StrPtr(summaryTitle), MB_OK Or MB_ICONINFO Or MB_TOPMOST Or MB_SETFOREGROUND
Else
MsgBox summary, vbInformation, "Success"
End If

' User dismissed the dialog - now pop the case folder so they
' land on the freshly-saved PDFs.
On Error Resume Next
Shell "explorer.exe """ & mainFolderPath & """", vbNormalFocus
On Error GoTo ErrorHandler

Set WshShell = Nothing
Set FSO = Nothing
GoTo CleanExit

'------------------------------------------------------------------
' ABORT PATH (user pressed ESC)
'------------------------------------------------------------------
AbortProcess:
AutoRestoreRuntime

On Error Resume Next
AppActivate Application.caption
On Error GoTo 0
MsgBox "You safely canceled the process. Any PDFs already downloaded " & _
"are in the case folder." & vbCrLf & vbCrLf & _
"Note: any Edge processes still running will finish on their own " & _
"and their output will also land in the folder.", _
vbInformation, "Canceled"
GoTo CleanExit

' Catch-all for anything unexpected. We log the error on the audit
' sheet and show the analyst a dialog instead of dying silently.
ErrorHandler:
Dim errN As Long, errD As String, errS As String
errN = Err.Number
errD = Err.Description
errS = Err.source

On Error Resume Next
LogStep "ERROR Err " & errN & ": " & errD & " [src: " & errS & "]"

AutoRestoreRuntime
Application.StatusBar = False

MsgBox "Something went wrong and I had to stop." & vbCrLf & vbCrLf & _
"Error " & errN & ": " & errD & vbCrLf & _
"Source: " & errS & vbCrLf & vbCrLf & _
"Details are logged to " & Environ("TEMP") & "\osint_debug.log. " & _
"Any PDFs already saved are safe in the case folder. " & _
"You can re-run the macro; already-downloaded searches will be " & _
"overwritten with fresh copies.", _
vbCritical + vbSystemModal, "OSINT Error"
On Error GoTo 0
' fall through to CleanExit

CleanExit:
On Error Resume Next
AutoRestoreRuntime
ClearEdgeWarmUp     ' a warm-up the run stopped before finishing (v4.5)
Application.StatusBar = False
On Error GoTo 0

End Sub

' Refuses to run if the user's drive is close to full. Batch PDF
' runs can easily eat a few hundred MB and a half-written case
' folder is worse than no folder at all.
Private Function CheckDiskSpace() As Boolean
On Error Resume Next
Dim FSO As Object, drv As Object
Set FSO = CreateObject("Scripting.FileSystemObject")
Set drv = FSO.GetDrive(FSO.GetDriveName(Environ("USERPROFILE")))

Dim freeGB As Double
freeGB = drv.FreeSpace / (1024 ^ 3)
On Error GoTo 0

If freeGB < DISK_ABORT_GB Then
MsgBox "CRITICAL: Only " & Format(freeGB, "0.0") & " GB free on your VDI." & vbCrLf & _
"The tool needs at least " & DISK_ABORT_GB & " GB to run safely. Aborting." & vbCrLf & vbCrLf & _
"Please empty Recycle Bin, clear Downloads, or contact IT to free up space.", _
vbCritical, "Disk Full"
CheckDiskSpace = False
ElseIf freeGB < DISK_WARN_GB Then
Dim r As VbMsgBoxResult
r = MsgBox("WARNING: Only " & Format(freeGB, "0.0") & " GB free on your VDI." & vbCrLf & _
"A typical 20-search run uses ~700 MB. Continue anyway?", _
vbYesNo + vbExclamation, "Low Disk Space")
CheckDiskSpace = (r = vbYes)
Else
CheckDiskSpace = True
End If
End Function

' Small helper for the serial path - pokes the status bar so the
' analyst can see which search is currently running.
Private Sub SetSearchStatus(entityLabel As String, searchType As String)
Application.StatusBar = "OSINT: " & entityLabel & " -> " & searchType & "..."
End Sub

' Flips Excel into its fastest, least-distracting state while the
' macro runs (no calc, no screen redraw, no dialogs) and saves
' the original values so we can restore them on the way out.
Public Sub AutoPrepareRuntime()
On Error Resume Next
If m_runtimeApplied Then Exit Sub

With Application
m_origCalc = .Calculation
m_origScreenUpdate = .ScreenUpdating
m_origEvents = .EnableEvents
m_origAlerts = .DisplayAlerts
m_origCursor = .Cursor
m_origPrintComm = .PrintCommunication

.Calculation = xlCalculationManual
.ScreenUpdating = False
.EnableEvents = False
.DisplayAlerts = False
.Cursor = xlWait
.PrintCommunication = False
End With

m_runtimeApplied = True
On Error GoTo 0

TuneBackgroundApps
End Sub

Public Sub AutoRestoreRuntime()
On Error Resume Next

' Always try to restore priorities, even if Excel state wasn't
' applied - a half-way failure still might have tuned a few PIDs.
RestoreBackgroundApps

If Not m_runtimeApplied Then
Application.StatusBar = False
Exit Sub
End If

With Application
.Calculation = m_origCalc
.ScreenUpdating = m_origScreenUpdate
.EnableEvents = m_origEvents
.DisplayAlerts = m_origAlerts
.Cursor = m_origCursor
.PrintCommunication = m_origPrintComm
.StatusBar = False
End With

m_runtimeApplied = False
On Error GoTo 0
End Sub

' If a previous OSINT run died before AutoRestoreRuntime fired
' (VBE Reset, "End" on a runtime error, Excel killed mid-batch...)
' Excel stays in our muted mode: Calculation = manual, EnableEvents
' off, DisplayAlerts off, etc. In Excel 365 that shows up on every
' formula as a yellow "Stale" badge with the value struck through,
' which is alarming on hidden backend sheets the analyst can't fix
' from the ribbon.
'
' This sub force-clears that residue. It only intervenes when it
' sees clear OSINT-shaped fingerprints (our status-bar prefix, or
' the trifecta of muted Excel toggles) so it never accidentally
' overrides a user who genuinely keeps Excel on manual calc.
Private Sub ForceClearStaleOSINTState()
On Error Resume Next

Dim looksStale As Boolean
looksStale = False

' Smoking gun #1: our own status-bar message is still up.
Dim sb As Variant
sb = Application.StatusBar
If VarType(sb) = vbString Then
If InStr(1, CStr(sb), "OSINT", vbTextCompare) > 0 Then looksStale = True
End If

' Smoking gun #2: the trifecta of toggles we mute together.
' A normal user would never have all three flipped at once.
If Not looksStale Then
If Application.Calculation = xlCalculationManual And _
Application.EnableEvents = False And _
Application.DisplayAlerts = False Then
looksStale = True
End If
End If

If Not looksStale Then Exit Sub

LogStep "RECOVER: stale OSINT state detected on entry - force-clearing " & _
"(calc/events/alerts/cursor/screen/print/statusbar)"

With Application
.Calculation = xlAutomatic
.EnableEvents = True
.ScreenUpdating = True
.DisplayAlerts = True
.Cursor = xlDefault
.PrintCommunication = True
.StatusBar = False
End With

' Lift any background-app priorities the dead run lowered.
' Safe no-op if nothing is currently tuned down.
RestoreBackgroundApps

' Reset our flag so the new run's AutoPrepareRuntime starts
' from a clean baseline (it'll save the freshly-restored state
' as the "original" to put back later).
m_runtimeApplied = False

On Error GoTo 0
End Sub

' Public, manual-recovery entry point. Bind it to a button or run
' it from Alt+F8 if the workbook ever ends up with "Stale" cell
' indicators / events not firing / formulas not recalculating
' after an OSINT run that didn't tear down cleanly.
'
' Safe to run any time - it's a no-op if there's nothing to clean.
Public Sub OSINT_RecoverState()
On Error Resume Next

Dim took As String

' Authoritative path: we have saved originals from a still-live
' AutoPrepareRuntime, restore them exactly.
If m_runtimeApplied Then
AutoRestoreRuntime
took = "Restored Excel state from saved originals."
Else
' Fallback path: no saved originals, but state may still
' look stuck. ForceClearStaleOSINTState only fires if it
' sees real OSINT residue.
ForceClearStaleOSINTState
took = "Force-cleared any leftover OSINT state. " & _
"(If Excel was already healthy, nothing changed.)"
End If

' Always-safe housekeeping regardless of which path ran.
Application.StatusBar = False
RestoreBackgroundApps

' Nudge a recalc so any "Stale" badges clear immediately
' instead of waiting for the next edit.
On Error Resume Next
Application.CalculateFull
On Error GoTo 0

MsgBox took & vbCrLf & vbCrLf & _
"Calculation, events, alerts, screen updates, status bar and " & _
"background-app priorities are back to defaults. " & _
"Stale-cell indicators have been cleared.", _
vbInformation, "OSINT Recover"

On Error GoTo 0
End Sub

' Drop Teams / Outlook / OneDrive to BelowNormal so they stop
' fighting Edge for the 2 vCPUs. Remembers the PIDs we actually
' managed to change, so RestoreBackgroundApps can put them back.
' Uses WMI, which is usable on locked-down VDIs without admin.
' v4.5: one WMI query for all of them (it was one per name).
Private Sub TuneBackgroundApps()
If Not TUNE_BACKGROUND_PRIORITIES Then Exit Sub

Set m_tunedPids = New Collection
On Error Resume Next

Dim wmi As Object
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
If wmi Is Nothing Then Exit Sub

Const PRIORITY_BELOW_NORMAL As Long = 16384
Dim procs As Object, p As Object
Dim lowered As Long

Set procs = wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE " & BackgroundAppFilter())
If Not procs Is Nothing Then
For Each p In procs
If p.SetPriority(PRIORITY_BELOW_NORMAL) = 0 Then
m_tunedPids.Add CLng(p.ProcessId), CStr(p.ProcessId)
lowered = lowered + 1
End If
Next p
End If

If lowered > 0 Then
LogStep "BG TUNE: lowered " & lowered & " background process(es) to BelowNormal"
End If
End Sub

' The WMI filter for the processes TuneBackgroundApps de-prioritises.
' Upper/lower case matches what Task Manager / WMI actually report (WQL
' compares the names without regard to case anyway).
Private Function BackgroundAppFilter() As String
Dim targets As Variant, target As Variant, f As String
targets = Array( _
"Teams.exe", "ms-teams.exe", "msteams.exe", _
"msedgewebview2.exe", _
"OUTLOOK.EXE", _
"OneDrive.exe")
For Each target In targets
If Len(f) > 0 Then f = f & " OR "
f = f & "Name = '" & Replace(CStr(target), "'", "''") & "'"
Next target
BackgroundAppFilter = f
End Function

' Lifts every PID we tuned back to Normal. Processes that have
' exited in the meantime are just ignored. v4.5: one WMI query, by the
' same names (it was one per process); only the PIDs we lowered are
' touched.
Private Sub RestoreBackgroundApps()
If m_tunedPids Is Nothing Then Exit Sub
If m_tunedPids.count = 0 Then
Set m_tunedPids = Nothing
Exit Sub
End If

On Error Resume Next

Dim wmi As Object
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
If wmi Is Nothing Then
Set m_tunedPids = Nothing
Exit Sub
End If

Const PRIORITY_NORMAL As Long = 32
Dim procs As Object, p As Object, v As Variant
Dim restored As Long

Set procs = wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE " & BackgroundAppFilter())
If Not procs Is Nothing Then
For Each p In procs
Err.Clear
v = m_tunedPids(CStr(p.ProcessId))
If Err.Number = 0 Then
If p.SetPriority(PRIORITY_NORMAL) = 0 Then
restored = restored + 1
End If
End If
Next p
End If
Err.Clear

LogStep "BG TUNE: restored " & restored & " background process(es) to Normal"
Set m_tunedPids = Nothing
End Sub

' Fires a throwaway HEAD request to Google so the DNS + TLS
' handshake is already cached by the time Edge gets here. We fire
' and forget - there's no point waiting for the response.
Public Sub AutoPrewarmDNS()
On Error Resume Next
Dim http As Object
Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
http.SetTimeouts 1500, 2000, 3000, 3000
http.Open "HEAD", "https://www.google.com/", True   ' True = async
http.Send
' Intentionally NOT calling WaitForResponse - fire and forget.
Set http = Nothing
On Error GoTo 0
End Sub

' Edge warm-up (v4.5). Each worker profile prints Google's homepage once,
' headless (--print-to-pdf, hidden; it exits by itself), before its first
' search: the profile picks up Google's session cookies (NID, consent...)
' instead of the searches being the first thing it says to Google, any
' first-run cost is paid, and the page is checked for Google's privacy page
' (v4.2) - a profile that hasn't accepted it gets the solve windows before
' the first search. PrewarmEdgeProfiles starts it while the analyst reads
' the Starting Searches box; WarmEdgeProfileCookies, just before the first
' search, waits for it and clears up. Up to v4.4 this took two rounds of
' Edge launches (about:blank at the prompt, then google.com) and a fixed
' 8-second wait.
' A hidden warm-up seeds cookies but carries less weight with Google than a
' real window (the Profile Warm-Up button, Module6), and it can't accept the
' privacy page - nothing clicks in it.
Public Sub PrewarmEdgeProfiles()
On Error Resume Next
If Not USE_HEADLESS Then Exit Sub

Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
Dim FSO As Object: Set FSO = CreateObject("Scripting.FileSystemObject")
Dim w As Long, profilePath As String, warmPdf As String, cmd As String
Dim browserExe As String, pageURL As String, fired As Long

m_warmStarted = False
Erase m_warmFired
m_warmGoogle = WARM_PROFILE_COOKIES_ENABLED
If m_warmGoogle Then pageURL = "https://www.google.com/?hl=en" Else pageURL = "about:blank"

browserExe = GetEdgePath()
If Len(browserExe) = 0 Then Exit Sub
If Dir(browserExe) = "" Then Exit Sub

For w = 0 To MAX_PARALLEL - 1
profilePath = GetWorkerProfilePath(w)
If Not FSO.FolderExists(profilePath) Then FSO.CreateFolder profilePath
warmPdf = WarmPdfPath(w)
If Dir(warmPdf) <> "" Then Kill warmPdf

cmd = """" & browserExe & """" & _
" --headless=new" & _
" --disable-gpu" & _
" --user-data-dir=""" & profilePath & """" & _
" --no-first-run" & _
" --no-default-browser-check" & _
" --disable-logging --log-level=3" & _
" --disable-sync" & _
" --disable-extensions" & _
" --mute-audio" & _
" --print-to-pdf=""" & warmPdf & """" & _
" """ & pageURL & """"

Err.Clear
wsh.Run cmd, 0, False   ' 0 = hidden (headless has no window anyway)
If Err.Number = 0 Then
m_warmFired(w) = True
fired = fired + 1
End If
Next w

If fired > 0 Then
m_warmStarted = True
m_warmStartT = Timer
LogStep "COOKIE WARM: started " & fired & " headless warm-up(s) (" & _
IIf(m_warmGoogle, "Google's homepage", "a blank page - the cookie warm-up is off") & _
") while the analyst reads the prompts"
End If
On Error GoTo 0
End Sub

' The page a worker's warm-up prints to (google.com's own - no case data).
Private Function WarmPdfPath(ByVal w As Long) As String
WarmPdfPath = Environ("TEMP") & "\osint_cookiewarm_w" & w & ".pdf"
End Function

' True while an Edge has the worker's profile open (its lockfile is there).
Private Function ProfileLockHeld(ByVal w As Long) As Boolean
On Error Resume Next
ProfileLockHeld = (Len(Dir(GetWorkerProfilePath(w) & "\lockfile", vbHidden Or vbSystem)) > 0)
End Function

' Finishes the warm-up just before the first search: starts it now if the
' prompt didn't, waits until each page is printed and its Edge has closed
' by itself (Edge saves the cookies when it closes - ended by force, it
' loses any from the last 30 seconds), WARM_CHECK_MAX_SEC from the start at
' most; checks the pages for Google's privacy page; ends an Edge still open
' after that (one scan for both) and drops the pages. No extra Edge launch.
Public Sub WarmEdgeProfileCookies()
On Error Resume Next
If Not m_warmStarted Then
If Not WARM_PROFILE_COOKIES_ENABLED Then Exit Sub
PrewarmEdgeProfiles
If Not m_warmStarted Then Exit Sub
End If

Dim w As Long, warmPdf As String, sz As Long, waitT As Single
Dim lastSz(0 To MAX_PARALLEL - 1) As Long, ready(0 To MAX_PARALLEL - 1) As Boolean
Dim allReady As Boolean, stuck As Long

waitT = Timer
Application.StatusBar = "OSINT: finishing the Google warm-up..."

' Ready = the page is printed (a size that holds between two looks) and
' its Edge is gone (the profile's lockfile with it).
Do
allReady = True
For w = 0 To MAX_PARALLEL - 1
If m_warmFired(w) And Not ready(w) Then
warmPdf = WarmPdfPath(w)
sz = 0
If Dir(warmPdf) <> "" Then sz = FileLen(warmPdf)
If sz > 0 And sz = lastSz(w) And Not ProfileLockHeld(w) Then
ready(w) = True
Else
allReady = False
End If
lastSz(w) = sz
End If
Next w
If allReady Then Exit Do
If EcmElapsed(m_warmStartT) >= WARM_CHECK_MAX_SEC Then Exit Do
SmartWait 0.25, True
Loop

' v4.2: is the warm-up page Google's privacy page? Read from the PDF.
Dim ev As String, evTitle As Boolean
If m_warmGoogle Then
For w = 0 To MAX_PARALLEL - 1
If m_warmFired(w) Then
warmPdf = WarmPdfPath(w)
ev = "?"
If lastSz(w) > 0 Then ev = PdfPrivacyEvidence(warmPdf, evTitle)
If ev = "?" Then
LogStep "WARM-UP CHECK: w" & w & " - no warm-up page to check"
ElseIf ev = "" Then
LogStep "WARM-UP CHECK: w" & w & " - no privacy page"
ElseIf Not EvidenceIsPrivacyPage(ev, evTitle) Then
LogStep "WARM-UP CHECK: w" & w & " - " & ev & ", taken as results this run"
Else
' Kept as a sample of the page (google.com's own - no case data).
FileCopy warmPdf, Environ("TEMP") & "\osint_privacy_sample_w" & w & ".pdf"
LogStep "WARM-UP CHECK: w" & w & " shows Google's privacy page (" & ev & _
") - the windows open before the first search"
If CAPTCHA_HUMAN_SOLVE_ENABLED And m_consentSolves < CONSENT_MAX_SOLVES Then
m_humanSolvePending = True
m_solveForConsent = True
If evTitle Then m_solveSawTitle = True
End If
End If
End If
Next w
End If

' An Edge still on its profile by now is ended - one scan for both - and
' the warm-up pages are dropped.
For w = 0 To MAX_PARALLEL - 1
If m_warmFired(w) Then
If ProfileLockHeld(w) Then stuck = stuck + 1
End If
Next w
If stuck > 0 Then KillEdgeWorkerProcesses -1
For w = 0 To MAX_PARALLEL - 1
warmPdf = WarmPdfPath(w)
If Dir(warmPdf) <> "" Then Kill warmPdf
Next w

LogStep "COOKIE WARM: done " & Format(EcmElapsed(m_warmStartT), "0.0") & "s after it started (waited " & _
Format(EcmElapsed(waitT), "0.0") & "s here; " & _
IIf(stuck > 0, stuck & " Edge still open - ended", "Edge closed by itself") & ")"
m_warmStarted = False
Erase m_warmFired
Application.StatusBar = False
On Error GoTo 0
End Sub

' A warm-up started at the prompt but not finished - the run stopped first
' (Nothing To Do, cancelled...). Its Edge closes by itself; its pages are
' dropped.
Private Sub ClearEdgeWarmUp()
Dim w As Long
On Error Resume Next
If Not m_warmStarted Then Exit Sub
For w = 0 To MAX_PARALLEL - 1
If Dir(WarmPdfPath(w)) <> "" Then Kill WarmPdfPath(w)
Next w
m_warmStarted = False
Erase m_warmFired
End Sub

' Nudge Excel to the top so the next InputBox / MsgBox isn't hidden
' behind something.
Private Sub ForcePromptToFront()
On Error Resume Next
AppActivate Application.caption
DoEvents
On Error GoTo 0
End Sub

' Direct Win32 MessageBoxW call with TOPMOST + SETFOREGROUND.
' VBA's own MsgBox (even with vbSystemModal) loses the z-order
' fight on Citrix / V2 Cloud, so we go around it and talk to
' user32 directly. Returns Win32 IDOK / IDYES / IDNO.
Private Function TopMostMsgBox(ByVal msg As String, _
ByVal title As String, _
ByVal flags As Long) As Long
Beep   ' audible cue for the analyst
On Error Resume Next
AppActivate Application.caption
DoEvents
On Error GoTo 0
TopMostMsgBox = MessageBoxW(0, StrPtr(msg), StrPtr(title), _
flags Or MB_TOPMOST Or MB_SETFOREGROUND Or MB_SYSTEMMODAL)
End Function

'------------------------------------------------------------------
' Search mode selection (v3.6)
'------------------------------------------------------------------
' Real 3-button chooser (frmSearchMode) - Fast / Optimised / Visible
' / Cancel, same pattern as the existing UserForm1 (Transaction
' Files / Non Alerted / Cancel). Requires frmSearchMode to have been
' built in the VBA IDE's form designer first (its button layout
' lives in a binary blob, not something pasteable as plain code) -
' see frmSearchMode.frm for the code-behind and build steps.
'
' Returns False if the analyst cancelled (caller should abort the
' run), True once m_searchMode/USE_HEADLESS/jitter are all set.
Private Function PromptForSearchMode() As Boolean
frmSearchMode.Show vbModal

If frmSearchMode.userCancelled Then
PromptForSearchMode = False
Else
ApplySearchMode CLng(frmSearchMode.SelectedMode)
PromptForSearchMode = True
End If

Unload frmSearchMode
End Function

' Sets USE_HEADLESS and the per-mode jitter window for the rest of
' the run. Called once, right after the analyst picks a mode.
Private Sub ApplySearchMode(ByVal mode As OsintSearchMode)
m_searchMode = mode
Select Case mode
Case smFast
' Speed: a 2-3s gap, no circuit-breaker or retry backoff.
USE_HEADLESS = True
m_launchDelayMinSec = FAST_LAUNCH_DELAY_MIN_SEC
m_launchDelayMaxSec = FAST_LAUNCH_DELAY_MAX_SEC
m_protectionsOn = False
Case smOptimised
' What Fast used to be: modest jitter WITH all protections on.
USE_HEADLESS = True
m_launchDelayMinSec = OPTIMISED_LAUNCH_DELAY_MIN_SEC
m_launchDelayMaxSec = OPTIMISED_LAUNCH_DELAY_MAX_SEC
m_protectionsOn = True
Case smVisible
USE_HEADLESS = False
' Jitter doesn't apply on this path - RunSearchBatchSerial /
' PrintSearchToPDF_Interactive is inherently serial and already
' paced by real dialog choreography. Values set anyway so
' SetWorkerCooldown has something sane if it's ever reached.
m_launchDelayMinSec = OPTIMISED_LAUNCH_DELAY_MIN_SEC
m_launchDelayMaxSec = OPTIMISED_LAUNCH_DELAY_MAX_SEC
m_protectionsOn = True
End Select
LogStep "MODE: search mode set to " & modeName(mode) & _
" (USE_HEADLESS=" & USE_HEADLESS & ", jitter=" & _
m_launchDelayMinSec & "-" & m_launchDelayMaxSec & "s, protections=" & _
m_protectionsOn & ")"
End Sub

Private Function modeName(ByVal mode As OsintSearchMode) As String
Select Case mode
Case smFast: modeName = "Fast"
Case smOptimised: modeName = "Optimised"
Case smVisible: modeName = "Visible"
Case Else: modeName = "Unknown"
End Select
End Function

'------------------------------------------------------------------
' File-based step log. Writes one timestamped line per call to
' %TEMP%\osint_debug.log. Survives VBA crashes, hangs, Excel kills.
'------------------------------------------------------------------
Public Sub LogStep(ByVal msg As String)
On Error Resume Next
Dim fnum As Integer, logPath As String, attempt As Long
logPath = Environ("TEMP") & "\osint_debug.log"
' Retry up to 3x with Shared lock so Notepad/Notepad++ holding the
' file open cannot silently swallow log lines.
For attempt = 1 To 3
fnum = FreeFile
Err.Clear
Open logPath For Append Shared As #fnum
If Err.Number = 0 Then
Print #fnum, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & msg
Close #fnum
Exit For
End If
Next attempt
On Error GoTo 0
End Sub

Public Function BuildEdgeArgs(ByVal url As String) As String
' Only the interactive fallback (USE_HEADLESS = False) uses this.
' Flags picked to play nicely with V2 Cloud's no-GPU environment.
BuildEdgeArgs = _
"--disable-gpu --disable-gpu-compositing --disable-software-rasterizer " & _
"--disable-background-timer-throttling --disable-renderer-backgrounding " & _
"--disable-backgrounding-occluded-windows " & _
"--disable-features=CalculateNativeWinOcclusion,VizDisplayCompositor " & _
"--renderer-process-limit=2 " & _
"--no-first-run --no-default-browser-check --disable-sync --disable-extensions " & _
"--lang=en-US """ & url & """"
End Function


' ---- Gap-fill filter (v3.8) ----
' A re-run used to re-fire EVERY search in the case, even the ones
' that already came back clean. On a batch where 5 of 25 got
' CAPTCHA-blocked that's 20 needless requests against the very rate
' limit doing the blocking - each retry making the next retry more
' likely to fail. This offers to queue only the searches that don't
' already have a good PDF on disk.
'
' Stays silent on a first run (nothing on disk yet = nothing to
' skip), so it never adds a click to the normal path.
'
' Returns either the original collection or a filtered copy.
Private Function MaybeFilterToFailedOnly(ByVal tasks As Collection) As Collection
On Error GoTo Fallback

Dim i As Long, goodCount As Long
For i = 1 To tasks.count
If TaskHasGoodResult(tasks(i)) Then goodCount = goodCount + 1
Next i

' First run (or everything previously failed) - nothing to offer.
If goodCount = 0 Then
Set MaybeFilterToFailedOnly = tasks
Exit Function
End If

Dim pendingCount As Long
pendingCount = tasks.count - goodCount

Dim resp As Long
resp = TopMostMsgBox( _
"This case already has " & goodCount & " good result(s) saved from a " & _
"previous run, and " & pendingCount & " that are missing or were " & _
"blocked (Google's 'Verifying your request' page, a CAPTCHA, a search that " & _
"found little, or Google's privacy page)." & vbCrLf & vbCrLf & _
"YES = re-run ONLY the " & pendingCount & " missing/failed search(es)." & vbCrLf & _
"   Recommended - far fewer requests, so much less likely to trip" & vbCrLf & _
"   the block again. Existing good results are left untouched." & vbCrLf & vbCrLf & _
"NO = re-run all " & tasks.count & " from scratch (overwrites everything).", _
"Re-run Failed Only?", MB_YESNO Or MB_ICONQUESTION Or MB_TOPMOST)

If resp <> IDYES Then
LogStep "GAP-FILL: analyst chose FULL re-run of all " & tasks.count & " task(s)"
Set MaybeFilterToFailedOnly = tasks
Exit Function
End If

Dim filtered As New Collection
For i = 1 To tasks.count
If Not TaskHasGoodResult(tasks(i)) Then filtered.Add tasks(i)
Next i

LogStep "GAP-FILL: re-running " & filtered.count & " missing/failed task(s), " & _
"skipping " & goodCount & " already-good (saved " & goodCount & " request(s))"
Set MaybeFilterToFailedOnly = filtered
Exit Function

Fallback:
' Any trouble inspecting the folder - fail open to a normal full run
' rather than silently skipping work.
LogStep "GAP-FILL: filter failed (err " & Err.Number & ") - running full batch"
Set MaybeFilterToFailedOnly = tasks
End Function

' True only if this task's expected PDF is present AND big enough to
' be a real SERP. Anything missing, truncated, CAPTCHA-sized, or
' carrying a leftover _CAPTCHA_UNRESOLVED sidecar counts as needing
' another attempt.
Private Function TaskHasGoodResult(ByVal task As Variant) As Boolean
On Error GoTo NotGood

Dim savePath As String
savePath = CStr(task(1))

If Dir(savePath) = "" Then GoTo NotGood
' A small page isn't a result - unless the analyst kept it as one in Visible
' mode this run, Google having found little (v4.4).
If FileLen(savePath) < CAPTCHA_SIZE_HINT And Not SmallResultAccepted(savePath) Then GoTo NotGood
' Google's privacy page is about as big as a results page (v4.2).
If PdfIsConsentPage(savePath) Then GoTo NotGood
' Nor is a page with no Google results page in it, whatever its size -
' Google's "Verifying your request" page can print over 100 KB (v4.9).
If PdfIsCheckPage(savePath) And Not SmallResultAccepted(savePath) Then GoTo NotGood

' A full-size PDF (>= CAPTCHA_SIZE_HINT) at the expected name IS a real
' result - the search succeeded. A leftover _CAPTCHA_UNRESOLVED sidecar
' from an earlier blocked attempt does NOT change that: a late/retry
' browser write can land a clean page after the block was flagged, so
' both files end up on disk. The clean full-size file wins; the flag is
' stale (the safety sweep deletes it). Do NOT report a saved full-size
' result as unresolved - that double-counted it and fired a bogus re-run
' prompt for a search that had actually succeeded.
TaskHasGoodResult = True
Exit Function

NotGood:
TaskHasGoodResult = False
End Function

' Reorders the task queue so the statistically heavier searches
' run first. Based on past run logs the fat-tail outliers are
' almost always "Negative News" queries (20-70 s each, vs 10-15 s
' for a plain name search), so if they land at the end of the
' queue one of the workers is stuck on a 60 s task while the other
' sits idle. Launching them first means by the time we get to the
' tail both workers are on short tasks and finish together.
'
' Stable sort - within a weight bucket, original order is kept so
' per-entity ordering is mostly preserved.
Private Function SortTasksHeaviestFirst(ByVal tasks As Collection) As Collection
Dim n As Long: n = tasks.count
If n <= 1 Then
Set SortTasksHeaviestFirst = tasks
Exit Function
End If

Dim weights() As Long
Dim ordered() As Variant
ReDim weights(1 To n)
ReDim ordered(1 To n)

Dim i As Long, a As Variant, desc As String
For i = 1 To n
a = tasks(i)
desc = LCase$(CStr(a(3)))
Select Case True
Case InStr(desc, "negative news") > 0: weights(i) = 10
Case InStr(desc, "name + address") > 0: weights(i) = 5
Case Else:                              weights(i) = 1
End Select
ordered(i) = a
Next i

' Insertion sort - descending, stable. n is small (under ~30).
Dim j As Long, wKey As Long, aKey As Variant
For i = 2 To n
wKey = weights(i)
aKey = ordered(i)
j = i - 1
Do While j >= 1
If weights(j) < wKey Then
weights(j + 1) = weights(j)
ordered(j + 1) = ordered(j)
j = j - 1
Else
Exit Do
End If
Loop
weights(j + 1) = wKey
ordered(j + 1) = aKey
Next i

Dim result As New Collection
For i = 1 To n
result.Add ordered(i)
Next i

LogStep "SORT: reordered " & n & " tasks (heavy first) - heaviest weight=" & _
weights(1) & ", lightest=" & weights(n)

Set SortTasksHeaviestFirst = result
End Function

' ============================ Search engine ============================
'
' Runs a flat collection of search tasks. Each task is
' Array(query, savePath, pageNum, description, entityLabel).
'
' In headless mode we keep up to MAX_PARALLEL Edge processes busy at
' once across the whole batch - there's no per-entity boundary, so
' workers are never idle while some other entity's tasks are still
' queued. Anything that comes back suspiciously small (probably a
' CAPTCHA) is retried inline, with a growing backoff, until it either
' comes back clean or burns through every allowed attempt - it is
' NEVER accepted under its expected filename while still CAPTCHA-sized.
' Anything that times out gets the same inline-retry treatment.
'
' In interactive mode we just run them one at a time.
'
' Returns the number of tasks that produced a valid, non-CAPTCHA PDF
' on disk.
Private Function RunSearchBatch(tasks As Collection, wsh As Object) As Long
If tasks Is Nothing Then Exit Function
If tasks.count = 0 Then Exit Function

' Reset the per-run CAPTCHA counter here so it's correct regardless
' of which path (headless/interactive) actually runs.
m_captchaFlaggedCount = 0

' Reset circuit-breaker state for this run.
m_captchaWindowStart = Now
m_captchaHitsInWindow = 0
m_globalPauseUntil = #12:00:00 AM#
m_circuitTripCount = 0

' Reset human-solve state for this run.
m_humanSolvePending = False
m_lastHumanSolve = #12:00:00 AM#

' Small pages left for the Visible re-run (v4.5), this batch.
Set m_smallFlagged = New Collection

If USE_HEADLESS Then
RunSearchBatch = RunSearchBatchParallel(tasks, wsh)
Else
RunSearchBatch = RunSearchBatchSerial(tasks, wsh)
End If
End Function

Private Function RunSearchBatchParallel(tasks As Collection, wsh As Object) As Long
On Error Resume Next

Dim n As Long: n = tasks.count
If n = 0 Then Exit Function

Dim batchStartT As Single: batchStartT = Timer
LogStep "BATCH ALL start, n=" & n & ", maxParallel=" & MAX_PARALLEL

' Finish the Edge warm-up started at the prompt (PrewarmEdgeProfiles):
' wait for each profile's page and for its Edge to close, check the page
' for Google's privacy page, clear up. Every headless mode, Fast included;
' logged as COOKIE WARM, to set against "captchaFlagged=" at BATCH ALL end.
WarmEdgeProfileCookies

' Single main pass with inline retries. A task whose PDF lands at
' CAPTCHA size is requeued into the same pool (with a growing
' backoff so we don't immediately re-trip the same block) instead
' of running as a separate sequential pass, so the retries overlap
' the tail of the initial dispatch.
Dim mainSizes() As Long
DispatchTaskPass tasks, wsh, "main", mainSizes, False, TASK_TIMEOUT_SEC, CAPTCHA_MAX_ATTEMPTS_MAIN - 1
LogPassSizes "main", mainSizes

' Rescue check: did anything still end up missing (including
' anything that got flagged as CAPTCHA-exhausted and renamed out
' of the way)? Give those a further round of attempts at the
' longer retry timeout, with its own backoff-retry budget, before
' finally giving up on them.
' v4.5: not a small page that isn't the robot page (SMALL_PAGE_RETRIES) -
' a retry doesn't change it; the Visible re-run picks it up.
Dim rescueList As Collection
Set rescueList = New Collection
Dim i As Long, a As Variant, smallLeft As Long
For i = 1 To n
a = tasks(i)
If SmallPageFlagged(CStr(a(1))) Then
smallLeft = smallLeft + 1
Else
On Error Resume Next
If Dir(CStr(a(1))) = "" Or FileLen(CStr(a(1))) <= MIN_PDF_SIZE_BYTES Then
rescueList.Add tasks(i)
End If
On Error GoTo 0
End If
Next i
If smallLeft > 0 Then LogStep "RESCUE PASS: " & smallLeft & _
" small page(s) without the robot check left for the Visible re-run"

If rescueList.count > 0 And Not bAbort Then
LogStep "RESCUE PASS: " & rescueList.count & " files still missing - final retry"
Application.StatusBar = "OSINT: final rescue pass for " & rescueList.count & " missing file(s)..."
Dim rescueSizes() As Long
DispatchTaskPass rescueList, wsh, "rescue", rescueSizes, True, RETRY_TIMEOUT_SEC, CAPTCHA_MAX_ATTEMPTS_RESCUE - 1
LogPassSizes "rescue", rescueSizes
End If

' Final tally is taken straight from disk - that way any retry
' getting the file to a good state still gets counted. Anything
' still CAPTCHA-flagged was renamed out from under this path by
' DispatchTaskPass, so it correctly falls out of this count.
Dim finalSuccess As Long
For i = 1 To n
a = tasks(i)
On Error Resume Next
If FileLen(CStr(a(1))) > MIN_PDF_SIZE_BYTES Then
finalSuccess = finalSuccess + 1
End If
On Error GoTo 0
Next i

LogPostSolveTally "BATCH ALL"
LogStep "BATCH ALL end, success=" & finalSuccess & "/" & n & _
" wall=" & CLng(Timer - batchStartT) & "s rescue=" & rescueList.count & _
" captchaFlagged=" & m_captchaFlaggedCount

RunSearchBatchParallel = finalSuccess
End Function

' One line per pass: the smallest PDF that was ACCEPTED, set against the
' threshold. This is the number that would have shown the drift - when the
' CAPTCHA page grew to 90-99 KB, the smallest accepted size would have
' dropped from ~148 KB to ~90 KB overnight. DispatchTaskPass has always
' recorded these sizes; nothing ever read them until now.
Private Sub LogPassSizes(ByVal passLabel As String, sizes() As Long)
Dim i As Long, lo As Long, hi As Long
Dim smallest As Long, accepted As Long, lowMargin As Long

' Confirm the array is allocated BEFORE touching it, and do the counting
' with error trapping OFF. Under On Error Resume Next, an error in the
' "If sizes(i) >= ..." test resumes at the next line - which is INSIDE
' the If - so an unallocated array would count a phantom file and log
' "1 accepted, smallest 0 KB". A diagnostic that can print a false
' reading is worse than none.
lo = -1
On Error Resume Next
lo = LBound(sizes)
hi = UBound(sizes)
On Error GoTo 0
If lo = -1 Then Exit Sub

For i = lo To hi
If sizes(i) >= CAPTCHA_SIZE_HINT Then
accepted = accepted + 1
If smallest = 0 Or sizes(i) < smallest Then smallest = sizes(i)
If sizes(i) < CAPTCHA_WATCH_BYTES Then lowMargin = lowMargin + 1
End If
Next i
If accepted = 0 Then Exit Sub

On Error Resume Next      ' logging must never break the search run
LogStep "SIZES [" & passLabel & "]: " & accepted & " accepted, smallest " & _
Format$(smallest / 1024, "0") & " KB (threshold " & _
Format$(CAPTCHA_SIZE_HINT / 1024, "0") & " KB)" & _
IIf(lowMargin > 0, " - " & lowMargin & " LOW-MARGIN", "")
On Error GoTo 0
End Sub


' Runs one pass over a task list using the parallel worker pool.
' Fills finalSizes(1..n) with the size each task's PDF ends up at
' on disk, so the caller can decide if a retry is warranted.
'
' When preserveExisting is True (used on retry / rescue passes) we
' don't delete the existing PDF before relaunching Edge - instead
' we rename it to a .retrybak sidecar. If the retry produces a
' good file we drop the backup; if it fails we put the old file
' back. That way we never regress a file that was already working.
Private Sub DispatchTaskPass(tasks As Collection, _
wsh As Object, _
ByVal passLabel As String, _
ByRef finalSizes() As Long, _
Optional ByVal preserveExisting As Boolean = False, _
Optional ByVal timeoutSeconds As Long = 0, _
Optional ByVal maxRetries As Long = 0)
On Error GoTo Fail

Dim n As Long: n = tasks.count
If n = 0 Then
ReDim finalSizes(1 To 1)   ' guard against uninitialised array in caller
Exit Sub
End If

Randomize   ' seed Rnd() so CAPTCHA backoff jitter isn't identical every run

Dim qry() As String, pth() As String, pg() As Long
Dim dsc() As String, lbl() As String
If timeoutSeconds <= 0 Then timeoutSeconds = TASK_TIMEOUT_SEC

' Per-task bookkeeping:
'   st         - 0 pending / 1 running / 2 done / 3 failed
'   launchT    - when we kicked Edge off
'   firstSeenT - when the PDF first appeared on disk with any bytes
'   wk         - which worker slot the task is using
'   bak        - path of the preserved old PDF, if any
'   lastSize / stableHits - watch the file size settle before we
'                           call the task done, so we never catch
'                           Edge mid-write and mark a partial PDF.
'   durSecArr  - captured duration per task for the end-of-pass stats.
'   nextLaunchT - earliest time this task may be (re)launched. Lets
'                 a CAPTCHA backoff delay just this one task instead
'                 of stalling the whole worker pool.
Dim st() As Long
Dim launchT() As Date
Dim firstSeenT() As Date
Dim wk() As Long
Dim bak() As String
Dim hadBackup() As Boolean
Dim lastSize() As Long
Dim stableHits() As Long
Dim durSecArr() As Long
Dim retriesUsed() As Long      ' how many retry attempts already burned per task
Dim nextLaunchT() As Date
Dim backoffSec As Single
ReDim qry(1 To n), pth(1 To n), pg(1 To n), dsc(1 To n), lbl(1 To n)
ReDim st(1 To n), launchT(1 To n), firstSeenT(1 To n), wk(1 To n)
ReDim bak(1 To n), hadBackup(1 To n), lastSize(1 To n), stableHits(1 To n)
ReDim durSecArr(1 To n), retriesUsed(1 To n), nextLaunchT(1 To n)
ReDim finalSizes(1 To n)

' Track how much of the pass each worker was actually busy -
' lets us spot a lone worker holding up the whole batch at the tail.
Dim workerBusyT() As Date
Dim workerBusySec() As Long
Dim workerCooldownUntil() As Date
ReDim workerBusyT(0 To MAX_PARALLEL - 1)
ReDim workerBusySec(0 To MAX_PARALLEL - 1)
ReDim workerCooldownUntil(0 To MAX_PARALLEL - 1)
' Per worker: when its profile was first seen still in use by the last
' search's Edge, and whether that Edge has been ended for it already
' (see WorkerProfileReady).
Dim profileWaitSince() As Date
Dim profileForced() As Boolean
ReDim profileWaitSince(0 To MAX_PARALLEL - 1)
ReDim profileForced(0 To MAX_PARALLEL - 1)
Dim queueStartT As Date: queueStartT = Now

Dim i As Long, a As Variant
For i = 1 To n
a = tasks(i)
qry(i) = CStr(a(0))
pth(i) = CStr(a(1))
pg(i) = CLng(a(2))
dsc(i) = CStr(a(3))
If UBound(a) >= 4 Then lbl(i) = CStr(a(4)) Else lbl(i) = ""
Next i

Dim busy() As Boolean
ReDim busy(0 To MAX_PARALLEL - 1)

Dim doneCount As Long, runningCount As Long, successCount As Long
Dim w As Long, pendingFound As Boolean
Dim cmd As String
Dim sz As Long
Dim passStartT As Single: passStartT = Timer
Dim taskDurSec As Long
Dim currLabel As String

' Totals for "how long did the dispatcher sit idle" - lets us see
' whether the sleep/stagger knobs are well-tuned.
Dim launchCount As Long: launchCount = 0
Dim retryCount As Long: retryCount = 0    ' inline-retry firings inside this pass
Dim somethingCompletedThisCycle As Boolean
Dim idleSleepMs As Long: idleSleepMs = 0
Dim taskTimeoutSec As Long
Dim reapCounter As Long          ' counts completions toward the periodic orphan sweep
reapCounter = 0

LogStep "PASS [" & passLabel & "] start, n=" & n & ", maxRetries=" & maxRetries

Do
somethingCompletedThisCycle = False

' Human-solve: if a CAPTCHA flagged this, pause here, let the analyst
' solve it in visible windows, then resume. Requeues in-flight tasks
' (their headless Edge gets killed to free the profiles) so they
' re-run with the freshly-solved exemption cookies.
If m_humanSolvePending Then
DoHumanCaptchaSolve wsh, n, st, wk, busy, runningCount
End If

' Fill any free worker slots with pending tasks that are eligible
' to launch right now (a task backing off after a CAPTCHA hit
' won't be picked up again until its nextLaunchT has passed - it
' just sits pending while other tasks keep the workers busy). The
' launch stagger only fires for the initial ramp-up: once every
' worker has been launched once we stop staggering, so a
' mid-batch completion gets an instant relaunch.
' Pool-wide brake: while the circuit is open, no worker takes a
' new task. Anything already in flight is left to finish.
If CircuitIsOpen() Then
Application.StatusBar = "OSINT [" & passLabel & "]: rate-limited - " & _
"pausing " & CLng(DateDiff("s", Now, m_globalPauseUntil)) & "s " & _
"before resuming (" & doneCount & "/" & n & " saved)"
Else

For w = 0 To MAX_PARALLEL - 1
If bAbort Then Exit For
If Not busy(w) And Now >= workerCooldownUntil(w) Then
' The Edge of this worker's last search must be gone from its profile.
If Not WorkerProfileReady(w, profileWaitSince, profileForced) Then GoTo NextWorkerSlot
pendingFound = False
For i = 1 To n
If bAbort Then Exit For
If st(i) = 0 And Now >= nextLaunchT(i) Then
On Error Resume Next
If preserveExisting Then
bak(i) = pth(i) & ".retrybak"
If Dir(bak(i)) <> "" Then Kill bak(i)
If Dir(pth(i)) <> "" Then
Name pth(i) As bak(i)
hadBackup(i) = True
End If
Else
If Dir(pth(i)) <> "" Then Kill pth(i)
End If
On Error GoTo Fail

cmd = BuildHeadlessEdgeCmd(qry(i), pth(i), pg(i), w)
wsh.Run cmd, 0, False

st(i) = 1
launchT(i) = Now
workerBusyT(w) = Now         ' worker utilisation clock starts
wk(i) = w
busy(w) = True
runningCount = runningCount + 1
pendingFound = True
launchCount = launchCount + 1

LogStep "  TASK launch [" & i & "/" & n & "] w" & w & _
" running=" & runningCount & _
" [" & lbl(i) & "] " & dsc(i)

' Stagger only during initial fill, not mid-batch.
If launchCount <= MAX_PARALLEL Then
SmartWait t(LAUNCH_STAGGER_SEC), True
End If
Exit For
End If
Next i
If Not pendingFound Then Exit For
End If
NextWorkerSlot:
Next w

End If   ' circuit closed - normal launching

' Poll for completions or timeouts
For i = 1 To n
If st(i) = 1 Then
sz = 0
If Dir(pth(i)) <> "" Then
On Error Resume Next
sz = FileLen(pth(i))
On Error GoTo Fail
End If

' Remember the moment the PDF first shows up with any
' bytes - that's our proxy for Edge having finished
' booting and navigated to the SERP.
If sz > 0 And firstSeenT(i) = #12:00:00 AM# Then
firstSeenT(i) = Now
End If

If sz > MIN_PDF_SIZE_BYTES Then
If sz = lastSize(i) Then
stableHits(i) = stableHits(i) + 1
Else
lastSize(i) = sz
stableHits(i) = 0
End If

If stableHits(i) < 1 Then GoTo ContinuePollingTask
' Not yet ending in "%%EOF": Edge is still writing it, and a part-written
' PDF has none of its links yet - it would look like a check page (v4.9).
If Not PdfFileComplete(pth(i)) Then
If stableHits(i) < 10 Then GoTo ContinuePollingTask
End If

' Google's privacy page ("Before you continue to Google") prints about
' as big as a results page, so the size test below can't catch it -
' read the PDF's links (v4.2). A PDF Edge still holds gets a few more
' polls before it is taken as it is.
Dim consentMk As String, consentTitle As Boolean
consentMk = PdfPrivacyEvidence(pth(i), consentTitle)
If consentMk = "?" Then
If stableHits(i) < 10 Then GoTo ContinuePollingTask
consentMk = ""
End If
' How the searches do after a solve window (v4.3, LogPostSolveTally).
If m_postSolveOn Then
m_postSolveDone = m_postSolveDone + 1
If sz < CAPTCHA_SIZE_HINT Then m_postSolveSmall = m_postSolveSmall + 1
End If
If consentMk <> "" And Not EvidenceIsPrivacyPage(consentMk, consentTitle) Then
LogStep "  PRIVACY CHECK [" & i & "/" & n & "] w" & wk(i) & " " & consentMk & _
" - taken as results: the analyst saw no privacy page for link matches this run"
consentMk = ""
End If
If consentMk <> "" Then
m_consentHits = m_consentHits + 1
NoteConsentSearch lbl(i), dsc(i)
LogStep "  PRIVACY PAGE [" & i & "/" & n & "] w" & wk(i) & " " & sz & "B (" & consentMk & _
") - Google's 'Before you continue' page, not results - [" & lbl(i) & "] " & dsc(i)

' Open the solve windows so the analyst accepts it in the worker
' profiles, while this run still has solves left. Retrying without
' that just prints the same page again from the same profile.
If CAPTCHA_HUMAN_SOLVE_ENABLED And m_consentSolves < CONSENT_MAX_SOLVES Then
If Not m_solveForConsent Then
LogStep "  PRIVACY PAGE: solve windows armed (" & (m_consentSolves + 1) & "/" & _
CONSENT_MAX_SOLVES & " this run)"
End If
m_humanSolvePending = True
m_solveForConsent = True
If consentTitle Then m_solveSawTitle = True
End If

Dim consentCap As Long
If m_solveForConsent Then consentCap = maxRetries Else consentCap = CONSENT_PLAIN_RETRIES
If consentCap > maxRetries Then consentCap = maxRetries

workerBusySec(wk(i)) = workerBusySec(wk(i)) + DateDiff("s", workerBusyT(wk(i)), Now)
If retriesUsed(i) < consentCap Then
On Error Resume Next
If Dir(pth(i)) <> "" Then Kill pth(i)
On Error GoTo Fail
st(i) = 0                       ' back to pending - re-runs after the solve
retriesUsed(i) = retriesUsed(i) + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
retryCount = retryCount + 1
firstSeenT(i) = #12:00:00 AM#
lastSize(i) = 0
stableHits(i) = 0
nextLaunchT(i) = Now
LogStep "  TASK retry [" & i & "/" & n & "] privacy page - requeued (attempt " & _
(retriesUsed(i) + 1) & "/" & (consentCap + 1) & ")"
Else
' Out of attempts: rename it out of the way so it can never pass for
' a result, under a name that says what it is.
Dim consentFlag As String
consentFlag = FlagPathWithSuffix(pth(i), CONSENT_FLAG_SUFFIX)
On Error Resume Next
If Dir(consentFlag) <> "" Then Kill consentFlag
If Dir(pth(i)) <> "" Then Name pth(i) As consentFlag
If hadBackup(i) Then
If Dir(bak(i)) <> "" Then Name bak(i) As pth(i)
End If
On Error GoTo Fail
st(i) = 3
finalSizes(i) = 0
doneCount = doneCount + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
m_captchaFlaggedCount = m_captchaFlaggedCount + 1
LogStep "  TASK PRIVACY-PAGE [" & i & "/" & n & "] w" & wk(i) & " after " & _
(retriesUsed(i) + 1) & " attempt(s) - flagged as '" & consentFlag & _
"' (NOT counted as success) - [" & lbl(i) & "] " & dsc(i)
End If
GoTo ContinuePollingTask
End If

' Tiny PDF = almost certainly a CAPTCHA / interstitial.
' We never accept this under the expected filename:
' either we still have attempts left and requeue with a
' growing backoff (so we don't hammer Google right back
' into the same block), or we've burned every attempt and
' flag the file for a human instead of quietly reporting
' it as a good result. A full-size PDF with no Google results
' page in it - "Verifying your request" can print over 100 KB -
' goes the same way (v4.9).
Dim checkPage As Boolean
checkPage = False
If sz >= CAPTCHA_SIZE_HINT Then checkPage = PdfIsCheckPage(pth(i))
If sz < CAPTCHA_SIZE_HINT Or checkPage Then
' Is it Google's "I'm not a robot" page (v4.4)? Read from the PDF's title:
' only that page opens the solve windows. Every other small page opened
' them for nothing - the analyst found no check in them.
Dim robotPage As Boolean, smallCap As Long
robotPage = PdfIsRobotCheck(pth(i))

' Only the robot page counts against the pool-wide brake (v4.5) - a
' cluster of those means we should stop launching entirely, not just
' delay this one. Any other small page ("Verifying your request", a search
' that found little) comes back the same on a retry: it gets
' SMALL_PAGE_RETRIES, then is flagged for the Visible re-run.
If robotPage Then RegisterCaptchaHit
smallCap = maxRetries
If Not robotPage And smallCap > SMALL_PAGE_RETRIES Then smallCap = SMALL_PAGE_RETRIES

' Human-solve: flag that the analyst should solve a CAPTCHA. The
' dispatch loop picks this up at the next cycle boundary. Cooldown
' stops it re-prompting while a just-solved profile settles. We only
' arm once this task has already been retried HUMAN_SOLVE_RETRY_THRESHOLD
' times and is STILL blocked - a first-hit CAPTCHA that clears on retry
' never opens the disruptive visible window. Not again this run once the
' analyst has said the windows went straight to Google's results (v4.10).
If CAPTCHA_HUMAN_SOLVE_ENABLED And ROBOT_SOLVE_WINDOWS_ENABLED And robotPage _
And Not m_humanSolvePending And Not m_robotWindowsOff _
And retriesUsed(i) >= HUMAN_SOLVE_RETRY_THRESHOLD Then
If DateDiff("s", m_lastHumanSolve, Now) > HUMAN_SOLVE_COOLDOWN_SEC Then
m_humanSolvePending = True
' The solve windows open this search (v4.3), on the profile Google
' stopped, so the check shows in them.
m_solveURL = SearchURL(qry(i), pg(i))
LogStep "  HUMAN-SOLVE armed after " & retriesUsed(i) & " retr(ies) (" & _
"Google's 'I'm not a robot' page, by its title; PDF " & sz & "B)"
End If
End If

If retriesUsed(i) < smallCap Then
On Error Resume Next
If Dir(pth(i)) <> "" Then Kill pth(i)
On Error GoTo Fail

workerBusySec(wk(i)) = workerBusySec(wk(i)) + _
DateDiff("s", workerBusyT(wk(i)), Now)
st(i) = 0                       ' back to pending
retriesUsed(i) = retriesUsed(i) + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
retryCount = retryCount + 1
firstSeenT(i) = #12:00:00 AM#   ' reset bookkeeping
lastSize(i) = 0
stableHits(i) = 0

' Fast mode (protections off) skips the backoff wait entirely and
' relaunches immediately; Optimised/Visible use the growing backoff.
If m_protectionsOn Then
backoffSec = CAPTCHA_BACKOFF_BASE_SEC * (2 ^ (retriesUsed(i) - 1))
If backoffSec > CAPTCHA_BACKOFF_MAX_SEC Then backoffSec = CAPTCHA_BACKOFF_MAX_SEC
backoffSec = backoffSec + CSng(rnd() * 2#)   ' jitter so tasks don't relaunch in lockstep
Else
backoffSec = 0
End If
nextLaunchT(i) = DateAdd("s", CDbl(backoffSec), Now)

LogStep "  TASK retry [" & i & "/" & n & "] " & _
IIf(checkPage, "no results page in it, ", "CAPTCHA-size ") & sz & _
"B" & IIf(robotPage, " ('I'm not a robot' page)", " (no robot check, by its title)") & _
" - requeued (attempt " & (retriesUsed(i) + 1) & "/" & (smallCap + 1) & _
"), backing off " & Format(backoffSec, "0.0") & "s before relaunch"
Else
' Out of attempts. Very likely a persistent block (it
' could occasionally be a genuinely thin result page,
' but size alone can't tell us that, so we err toward
' flagging rather than silently trusting it). Rename
' it out of the way so it can never be mistaken for a
' clean result, and do NOT count it as a success.
workerBusySec(wk(i)) = workerBusySec(wk(i)) + _
DateDiff("s", workerBusyT(wk(i)), Now)

Dim flagPath As String
flagPath = FlagPathWithSuffix(pth(i), CAPTCHA_FLAG_SUFFIX)
On Error Resume Next
If Dir(flagPath) <> "" Then Kill flagPath
If Dir(pth(i)) <> "" Then Name pth(i) As flagPath
' Not the robot page: no rescue pass for it (v4.5).
If Not robotPage Then m_smallFlagged.Add True, LCase$(pth(i))
On Error GoTo Fail

If hadBackup(i) Then
On Error Resume Next
If Dir(bak(i)) <> "" Then Name bak(i) As pth(i)
On Error GoTo Fail
End If

st(i) = 3
finalSizes(i) = 0
doneCount = doneCount + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
m_captchaFlaggedCount = m_captchaFlaggedCount + 1

LogStep "  TASK CAPTCHA-EXHAUSTED [" & i & "/" & n & "] w" & wk(i) & _
" after " & (retriesUsed(i) + 1) & " attempt(s), last size=" & sz & _
"B" & IIf(checkPage, ", no results page in it", "") & IIf(robotPage, " ('I'm not a robot' page)", _
" (no robot check, by its title - left for the Visible re-run)") & _
" - flagged as '" & flagPath & "' (NOT counted as success) - [" & _
lbl(i) & "] " & dsc(i)
End If
GoTo ContinuePollingTask
End If

st(i) = 2
finalSizes(i) = sz
If sz < CAPTCHA_WATCH_BYTES Then
LogStep "  LOW-MARGIN ACCEPT [" & i & "/" & n & "] w" & wk(i) & " " & sz & _
"B - only " & (sz - CAPTCHA_SIZE_HINT) & "B above the CAPTCHA threshold (" & _
CAPTCHA_SIZE_HINT & "B). If several of these appear, the CAPTCHA page may " & _
"have grown again - check the saved PDF: " & pth(i)
End If
successCount = successCount + 1
doneCount = doneCount + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True

' Reap orphan Edge processes PERIODICALLY (every REAP_EVERY_N_TASKS
' completions) rather than after every single task. A headless launch
' leaves ~12-23 child processes that don't all self-exit; on a 2-vCPU VDI
' they can pile up and cause "NO FILE EVER" hangs. But the WMI kill costs
' ~1-2s and blocks the single-threaded dispatcher, so doing it every task
' added ~40-55s of overhead per run. With the launch pacing letting Edge
' self-clean between launches, a periodic sweep contains the pileup at a
' fraction of the cost. (Stuck tasks are still reaped immediately on
' timeout, below - that path is unconditional.)
reapCounter = reapCounter + 1
If reapCounter >= REAP_EVERY_N_TASKS Then
KillEdgeWorkerProcesses wk(i)
reapCounter = 0
End If

taskDurSec = DateDiff("s", launchT(i), Now)
durSecArr(i) = taskDurSec
workerBusySec(wk(i)) = workerBusySec(wk(i)) + _
DateDiff("s", workerBusyT(wk(i)), Now)
currLabel = lbl(i)

' Slice total duration into wait / Edge-start / render
' so the log tells us which phase ate the time.
Dim edgeStartSec As Long, renderSec As Long, waitSec As Long
waitSec = DateDiff("s", queueStartT, launchT(i))
If firstSeenT(i) <> #12:00:00 AM# Then
edgeStartSec = DateDiff("s", launchT(i), firstSeenT(i))
renderSec = DateDiff("s", firstSeenT(i), Now)
Else
edgeStartSec = -1
renderSec = -1
End If

LogStep "  TASK done  [" & i & "/" & n & "] w" & wk(i) & _
" wait=" & waitSec & "s edgeStart=" & edgeStartSec & _
"s render=" & renderSec & "s dur=" & taskDurSec & _
"s size=" & sz & "B running=" & runningCount

If hadBackup(i) Then
On Error Resume Next
If Dir(bak(i)) <> "" Then Kill bak(i)
On Error GoTo Fail
End If

Else
' Adaptive timeout: a task that's already been retried
' once gets the longer RETRY_TIMEOUT_SEC because
' those tend to be the genuinely-slow Google queries.
If retriesUsed(i) > 0 Then
taskTimeoutSec = RETRY_TIMEOUT_SEC
Else
taskTimeoutSec = timeoutSeconds
End If

If DateDiff("s", launchT(i), Now) > taskTimeoutSec Then
' Always free the worker first - the orphan
' Edge process needs killing whether we retry
' or give up.
KillEdgeWorkerProcesses wk(i)
workerBusySec(wk(i)) = workerBusySec(wk(i)) + _
DateDiff("s", workerBusyT(wk(i)), Now)
durSecArr(i) = DateDiff("s", launchT(i), Now)

Dim toFileState As String
If firstSeenT(i) = #12:00:00 AM# Then
toFileState = "NO FILE EVER"
Else
toFileState = "file seen after " & _
DateDiff("s", launchT(i), firstSeenT(i)) & "s"
End If

If retriesUsed(i) < maxRetries Then
' Inline retry: drop straight back into pending,
' the next free worker will pick it up.
On Error Resume Next
If Not preserveExisting Then
If Dir(pth(i)) <> "" Then Kill pth(i)
End If
On Error GoTo Fail

st(i) = 0
retriesUsed(i) = retriesUsed(i) + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
retryCount = retryCount + 1
firstSeenT(i) = #12:00:00 AM#
lastSize(i) = 0
stableHits(i) = 0
LogStep "  TASK retry [" & i & "/" & n & "] TIMEOUT after " & _
taskTimeoutSec & "s (" & toFileState & _
") - requeued (attempt " & (retriesUsed(i) + 1) & ")"
Else
' Out of retries - mark as final failure.
st(i) = 3
finalSizes(i) = 0
doneCount = doneCount + 1
runningCount = runningCount - 1
busy(wk(i)) = False
SetWorkerCooldown wk(i), workerCooldownUntil
somethingCompletedThisCycle = True
If hadBackup(i) Then
On Error Resume Next
If Dir(pth(i)) <> "" Then Kill pth(i)
If Dir(bak(i)) <> "" Then Name bak(i) As pth(i)
If Dir(pth(i)) <> "" Then finalSizes(i) = FileLen(pth(i))
On Error GoTo Fail
End If
LogStep "  TASK TIMEOUT [" & i & "/" & n & "] w" & wk(i) & _
" after " & taskTimeoutSec & "s (" & toFileState & _
") - [" & lbl(i) & "] " & dsc(i)
End If
End If
End If
ContinuePollingTask:
End If
Next i

' Status bar: show pass + most-recent entity + progress
If currLabel <> "" Then
Application.StatusBar = "OSINT [" & passLabel & "]: " & currLabel & " - " & _
doneCount & "/" & n & " saved, " & runningCount & " running"
Else
Application.StatusBar = "OSINT [" & passLabel & "]: " & _
doneCount & "/" & n & " saved, " & runningCount & " running"
End If

If bAbort Then Exit Do

' If a task just finished, loop back immediately so the launch
' phase can push work onto the now-free worker without waiting
' out a poll cycle. Only sleep when nothing changed this round.
If Not somethingCompletedThisCycle Then
SmartWait t(POLL_INTERVAL_SEC)
idleSleepMs = idleSleepMs + CLng(t(POLL_INTERVAL_SEC) * 1000)
End If
Loop While doneCount < n

' End-of-pass stats: how were the task durations distributed,
' and how saturated was each worker?
Dim passWallSec As Long: passWallSec = CLng(Timer - passStartT)
Dim minD As Long, maxD As Long, sumD As Long, countD As Long
Dim b0_10 As Long, b10_20 As Long, b20_30 As Long, b30_45 As Long, b45_60 As Long, b60p As Long
minD = 99999
For i = 1 To n
If durSecArr(i) > 0 Then
countD = countD + 1
sumD = sumD + durSecArr(i)
If durSecArr(i) < minD Then minD = durSecArr(i)
If durSecArr(i) > maxD Then maxD = durSecArr(i)
Select Case durSecArr(i)
Case Is < 10:  b0_10 = b0_10 + 1
Case Is < 20:  b10_20 = b10_20 + 1
Case Is < 30:  b20_30 = b20_30 + 1
Case Is < 45:  b30_45 = b30_45 + 1
Case Is < 60:  b45_60 = b45_60 + 1
Case Else:     b60p = b60p + 1
End Select
End If
Next i
If countD = 0 Then minD = 0

LogStep "PASS [" & passLabel & "] end, success=" & successCount & "/" & n & _
" wall=" & passWallSec & "s"
If countD > 0 Then
LogStep "  DIST [" & passLabel & "] min=" & minD & "s avg=" & (sumD \ countD) & _
"s max=" & maxD & "s | <10s=" & b0_10 & " <20s=" & b10_20 & _
" <30s=" & b20_30 & " <45s=" & b30_45 & " <60s=" & b45_60 & _
" 60+s=" & b60p
End If
For w = 0 To MAX_PARALLEL - 1
Dim utilPct As Long
If passWallSec > 0 Then utilPct = (workerBusySec(w) * 100) \ passWallSec
LogStep "  UTIL w" & w & " busy=" & workerBusySec(w) & "s/" & passWallSec & _
"s = " & utilPct & "%"
Next w
' Final safety sweep: guarantee no worker Edge process survives the
' end of this pass, even if one slipped past the per-task reap above.
' One scan for both workers (v4.5).
KillEdgeWorkerProcesses -1
LogStep "  DISP [" & passLabel & "] launches=" & launchCount & _
" inlineRetries=" & retryCount & _
" dispatcher-sleep=" & (idleSleepMs \ 1000) & "." & _
Format((idleSleepMs Mod 1000) \ 100, "0") & "s"
Exit Sub
Fail:
LogStep "PASS [" & passLabel & "] FAIL err=" & Err.Number & " desc=" & Err.Description
End Sub

' Sets a short random cooldown (m_launchDelayMinSec to
' m_launchDelayMaxSec, set per search mode by ApplySearchMode)
' before worker w is allowed to grab its next task - so each
' worker's own request cadence has natural human-ish gaps instead
' of firing back-to-back the instant a task completes. No-op if
' RANDOM_LAUNCH_DELAY_ENABLED is False.
' ---- Global CAPTCHA circuit-breaker (v3.8) ----
' Records one block. If CAPTCHA_CIRCUIT_THRESHOLD of them land
' inside CAPTCHA_CIRCUIT_WINDOW_SEC, the whole pool stops launching
' for CAPTCHA_CIRCUIT_PAUSE_SEC. Counting is windowed, so blocks
' scattered thinly across a long batch never trip it - only a burst
' does, which is exactly the shape of being actively rate-limited.
Private Sub RegisterCaptchaHit()
On Error Resume Next
If Not (CAPTCHA_CIRCUIT_ENABLED And m_protectionsOn) Then Exit Sub

' Roll the window forward if the last one has aged out.
If DateDiff("s", m_captchaWindowStart, Now) > CAPTCHA_CIRCUIT_WINDOW_SEC Then
m_captchaWindowStart = Now
m_captchaHitsInWindow = 0
End If

m_captchaHitsInWindow = m_captchaHitsInWindow + 1
If m_captchaHitsInWindow < CAPTCHA_CIRCUIT_THRESHOLD Then Exit Sub

' Already paused from an earlier trip - don't stack another.
If Now < m_globalPauseUntil Then Exit Sub

m_circuitTripCount = m_circuitTripCount + 1

If m_circuitTripCount > CAPTCHA_CIRCUIT_MAX_TRIPS Then
' Repeated trips mean pausing isn't clearing it - this is a
' sustained block, not a transient throttle. Stop burning time
' on it; remaining tasks will exhaust their retries and get
' flagged for a human, which is the honest outcome.
LogStep "CIRCUIT: tripped " & (m_circuitTripCount - 1) & " time(s) already and " & _
"blocks are still coming - giving up on pausing. Remaining searches " & _
"will be flagged rather than retried indefinitely."
Exit Sub
End If

m_globalPauseUntil = DateAdd("s", CAPTCHA_CIRCUIT_PAUSE_SEC, Now)
m_captchaHitsInWindow = 0
m_captchaWindowStart = Now

LogStep "CIRCUIT OPEN (trip " & m_circuitTripCount & "/" & CAPTCHA_CIRCUIT_MAX_TRIPS & _
"): " & CAPTCHA_CIRCUIT_THRESHOLD & " blocks within " & CAPTCHA_CIRCUIT_WINDOW_SEC & _
"s - pausing ALL launches for " & CAPTCHA_CIRCUIT_PAUSE_SEC & "s to let the " & _
"rate limit decay. In-flight tasks continue."
On Error GoTo 0
End Sub

' True while the pool is paused. Logs once on close so the resume
' point is visible in the log without spamming every poll cycle.
Private Function CircuitIsOpen() As Boolean
On Error Resume Next
If Not (CAPTCHA_CIRCUIT_ENABLED And m_protectionsOn) Then Exit Function
If m_globalPauseUntil = #12:00:00 AM# Then Exit Function

If Now < m_globalPauseUntil Then
CircuitIsOpen = True
Else
' Just expired - reset and note it once.
m_globalPauseUntil = #12:00:00 AM#
m_captchaWindowStart = Now
m_captchaHitsInWindow = 0
LogStep "CIRCUIT CLOSED - pause elapsed, resuming launches"
CircuitIsOpen = False
End If
On Error GoTo 0
End Function

' ---- Human-in-the-loop CAPTCHA solve (v4.0) ----
' Pauses the batch, opens one VISIBLE Edge per worker profile at a
' Google search (so the challenge appears), lets the analyst solve
' "I'm not a robot", then resumes the headless searches with the
' exemption cookies the solve just stored in each profile. Called
' from the dispatch loop; requeues any in-flight tasks so they re-run
' cleanly afterwards. v4.2: also used for Google's privacy page
' (m_solveForConsent), and the windows close normally, so what was done
' in them is saved.
Private Sub DoHumanCaptchaSolve(wsh As Object, ByVal n As Long, _
ByRef st() As Long, ByRef wk() As Long, ByRef busy() As Boolean, _
ByRef runningCount As Long)
On Error Resume Next

m_humanSolvePending = False   ' consume the flag up front
LogPostSolveTally "HUMAN-SOLVE"
LogStep "HUMAN-SOLVE: " & IIf(m_solveForConsent, "Google privacy page", "CAPTCHA") & _
" hit - pausing for analyst to solve"

Dim w As Long, i As Long

' 1. Kill the headless workers so their profiles are free for a
' visible Edge (can't share a --user-data-dir between two processes).
KillEdgeWorkerProcesses -1
SmartWait 1, True   ' let them die + release the profile locks
' v4.10: and wait for them to be gone. An Edge started on a profile whose
' last Edge is still exiting opens no window - it hands the address to
' that Edge, or finds the profile in use and quits - which is how only
' one of the two windows opened.
WaitWorkerEdgeGone SOLVE_PROFILE_FREE_SEC, "HUMAN-SOLVE"

' 2. Requeue anything that was in flight - it was about to fail on
' the CAPTCHA anyway; it'll re-run after the solve.
For i = 1 To n
If st(i) = 1 Then
st(i) = 0
If wk(i) >= 0 And wk(i) <= MAX_PARALLEL - 1 Then busy(wk(i)) = False
runningCount = runningCount - 1
End If
Next i

' 3. Open one VISIBLE Edge per worker profile at a Google search so
' the challenge (if any) is shown for the analyst. No ucbcb on this URL:
' these windows are where Google's privacy page SHOULD show, so it is
' accepted and kept in the profile.
' v4.3: for "I'm not a robot" (v4.4: the one CAPTCHA-size page that opens
' these windows), the blocked search itself instead, on the profile Google
' stopped, so the check shows there.
Dim forConsent As Boolean
forConsent = m_solveForConsent
m_solveForConsent = False
If forConsent Then m_consentSolves = m_consentSolves + 1
Dim solveURL As String
solveURL = "https://www.google.com/search?q=test&num=100&hl=en"
If Not forConsent And Len(m_solveURL) > 0 Then solveURL = m_solveURL
m_solveURL = ""
Dim stampBefore() As String
ReDim stampBefore(0 To MAX_PARALLEL - 1)
Application.StatusBar = "OSINT: opening browser window(s) for Google's check - wait for the box"
Dim edgeExe As String
edgeExe = GetEdgePath()
For w = 0 To MAX_PARALLEL - 1
stampBefore(w) = CookieStoreStamp(w)
OpenSolveWindow wsh, edgeExe, w, solveURL
Next w
' v4.10: count the windows that showed - one seen once counts, even if
' the analyst has closed it since. A profile whose window hasn't shown
' after SOLVE_WINDOW_WAIT_SEC, with no Edge running on it at all (its Edge
' handed the address on, or quit), gets its window opened once more; one
' whose Edge is still starting is left to it. -1: can't tell (WMI
' blocked). Either way the box goes up.
Dim isOpen() As Boolean, winsOpen As Long, openedAgain As Long
ReDim isOpen(0 To MAX_PARALLEL - 1)
winsOpen = -1
winsOpen = WaitSolveWindows(isOpen)
If winsOpen >= 0 And winsOpen < MAX_PARALLEL Then
For w = 0 To MAX_PARALLEL - 1
If Not isOpen(w) Then
If WorkerEdgePids(w).count = 0 Then
OpenSolveWindow wsh, edgeExe, w, solveURL
openedAgain = openedAgain + 1
End If
End If
Next w
LogStep "HUMAN-SOLVE: " & winsOpen & " of " & MAX_PARALLEL & " window(s) showed in " & _
SOLVE_WINDOW_WAIT_SEC & "s - " & openedAgain & " opened again"
If openedAgain > 0 Then winsOpen = WaitSolveWindows(isOpen)
End If
If winsOpen < 0 Then
LogStep "HUMAN-SOLVE: windows opened - how many can't be told (WMI blocked)"
Else
LogStep "HUMAN-SOLVE: " & winsOpen & " of " & MAX_PARALLEL & " window(s) showed"
End If
' v4.11: the "I'm not a robot" windows are read before anyone is asked
' anything. When every one went straight to Google's results there is
' nothing to clear: no box, taken as a No (step 4). The privacy-page
' windows are not read - their answer settles the link matches for the run.
Dim readHow As String, readVerdict As Long
If Not forConsent And winsOpen > 0 Then
Application.StatusBar = "OSINT: checking what Google shows in the browser window(s)..."
readVerdict = ReadRobotWindows(isOpen, readHow)
LogStep "HUMAN-SOLVE: read the windows - " & readHow & " -> " & _
Choose(readVerdict + 1, "can't tell, box shown", "all on results, no box", "check showing, box shown")
End If

' 4. Wait for the analyst. Human-paced - they clear the check / accept the
' privacy page in each window and let the results load; the tool closes
' the windows itself after (step 5). v4.10: the box gives the number of
' windows that showed. For "I'm not a robot" it asks
' whether a check showed at all: No - the windows went straight to Google's
' results - leaves nothing to clear in them, so no more of these windows
' open this run; searches still blocked go to the Visible re-run. v4.11:
' not asked when reading the windows found every one on Google's results -
' taken as that No, with no box.
Dim solveTitle As String, solveLead As String, winLine As String, winWhat As String
If forConsent Then
solveTitle = "Google Privacy Page"
solveLead = "Google is showing its privacy page ('Before you continue to Google') " & _
"to the searches, in place of the results."
Else
solveTitle = "Google's 'I'm not a robot' Check"
solveLead = "Google is stopping the searches with its 'I'm not a robot' check."
winWhat = ", on the blocked search"
End If
If winsOpen = 1 Then
winLine = "A browser window just opened" & winWhat & ". In it:"
ElseIf winsOpen > 1 Then
winLine = winsOpen & " browser windows just opened" & winWhat & " - one for each of the " & _
"background searches' Edge profiles, as Google checks each on its own. In each one:"
Else
' None seen (0), or can't tell (-1): the box goes up all the same.
winLine = "Browser windows should have just opened" & winWhat & ". In each one:"
End If
Dim solveMsg As String, askLinks As Boolean, inWin As String, itThey As String
inWin = IIf(winsOpen = 1, "in the window", "in any window")
itThey = IIf(winsOpen = 1, "it", "they")
solveMsg = solveLead & vbCrLf & vbCrLf & winLine & vbCrLf & _
"  1. If 'I'm not a robot' shows, tick it and complete the check." & vbCrLf & _
"  2. If Google's privacy page shows, accept it." & vbCrLf & _
"  3. If Google shows 'Verifying your request', wait for the Continue button " & _
"to turn blue, then click it. Don't refresh the page." & vbCrLf & _
"  4. Let the results page load." & vbCrLf & _
"A window already showing Google's results needs nothing." & vbCrLf & vbCrLf & _
"No need to close the windows: the tool closes them itself once you answer, " & _
"which saves what was done in them for the searches."
' Opened for link matches alone, before anything this run showed that the
' links mark the privacy page: the analyst's answer settles it for the
' rest of the run (v4.2). Yes is the default button.
askLinks = forConsent And Not m_solveSawTitle And Not m_linksConfirmed
m_solveSawTitle = False
If readVerdict <> 1 Then
Application.StatusBar = "OSINT: clear any check in the browser window(s), then answer the box"
End If
If readVerdict = 1 Then
m_robotWindowsOff = True
LogStep "HUMAN-SOLVE: the window(s) went straight to Google's results - closed with no box; " & _
"no more 'I'm not a robot' windows this run"
ElseIf askLinks Then
solveMsg = solveMsg & vbCrLf & vbCrLf & _
"Did Google's privacy page ('Before you continue to Google') show " & inWin & "?" & _
vbCrLf & vbCrLf & _
"Yes - it showed, and you accepted it." & vbCrLf & _
"No - " & itThey & " went straight to normal Google results."
If TopMostMsgBox(solveMsg, solveTitle, MB_YESNO Or MB_ICONQUESTION Or MB_TOPMOST) = IDNO Then
m_linksRefuted = True
LogStep "HUMAN-SOLVE: analyst saw no privacy page - a link match alone is taken as " & _
"results for the rest of this run"
Else
m_linksConfirmed = True
LogStep "HUMAN-SOLVE: analyst saw the privacy page - link matches confirmed for this run"
End If
ElseIf forConsent Then
TopMostMsgBox solveMsg & vbCrLf & vbCrLf & "Click OK when done.", _
solveTitle, MB_OK Or MB_ICONWARNING Or MB_TOPMOST
Else
solveMsg = solveMsg & vbCrLf & vbCrLf & _
"Did a check show " & inWin & "?" & vbCrLf & vbCrLf & _
"Yes - it showed, and you cleared it. The searches go on." & vbCrLf & _
"No - " & itThey & " went straight to Google's results" & IIf(winsOpen < 1, ", or none opened", "") & _
". Then there is nothing to " & _
"clear in these windows, so they won't open again this run; searches still " & _
"blocked are offered for a Visible re-run at the end."
If TopMostMsgBox(solveMsg, solveTitle, MB_YESNO Or MB_ICONQUESTION Or MB_TOPMOST) = IDNO Then
m_robotWindowsOff = True
LogStep "HUMAN-SOLVE: analyst saw no check - the windows went straight to results; " & _
"no more 'I'm not a robot' windows this run"
Else
LogStep "HUMAN-SOLVE: analyst cleared the check"
End If
End If

' 5. Let Edge close normally so it writes the cookies (the privacy page
' accepted, a solved CAPTCHA) to the profile: windows still open are
' asked to close, and only what is left after SOLVE_CLOSE_WAIT_SEC is
' ended by force. The old fixed 3s wait and forced close lost anything
' done less than 30s before it.
CloseWorkerBrowsers SOLVE_CLOSE_WAIT_SEC, SOLVE_CLOSE_WAIT_SEC, "HUMAN-SOLVE"

' 6. Each profile's cookie file before and after, so the debug log shows
' whether it reached the disk.
For w = 0 To MAX_PARALLEL - 1
LogStep "HUMAN-SOLVE: w" & w & " cookie file before [" & stampBefore(w) & _
"] after [" & CookieStoreStamp(w) & "]"
Next w

' 7. Reset gates so the batch resumes right away.
m_lastHumanSolve = Now
m_globalPauseUntil = #12:00:00 AM#
m_captchaHitsInWindow = 0
m_captchaWindowStart = Now
' Count the headless results from here on (v4.3, LogPostSolveTally).
m_postSolveOn = True
m_postSolveDone = 0
m_postSolveSmall = 0

LogStep "HUMAN-SOLVE: resuming (in-flight tasks requeued)"
Application.StatusBar = "OSINT: resuming searches..."
On Error GoTo 0
End Sub

' One line on how the headless searches did since the last solve window
' (v4.3) - counts only, no names - so the debug log shows whether a check
' cleared in a solve window ("I'm not a robot", or the privacy page) carries
' over to the searches. Logged before the next solve and at the end of the
' batch.
Private Sub LogPostSolveTally(ByVal where As String)
If Not m_postSolveOn Then Exit Sub
LogStep where & ": since the last solve window, " & m_postSolveSmall & " of " & _
m_postSolveDone & " headless result(s) were still under " & _
Format$(CAPTCHA_SIZE_HINT / 1024, "0") & " KB (a block page, not results)"
End Sub

Private Sub SetWorkerCooldown(ByVal w As Long, ByRef workerCooldownUntil() As Date)
On Error Resume Next
If Not RANDOM_LAUNCH_DELAY_ENABLED Then Exit Sub
Dim delaySec As Single
delaySec = m_launchDelayMinSec + rnd() * (m_launchDelayMaxSec - m_launchDelayMinSec)
workerCooldownUntil(w) = DateAdd("s", CDbl(delaySec), Now)
LogStep "  WORKER w" & w & " [" & modeName(m_searchMode) & "] cooldown " & _
Format(delaySec, "0.0") & "s before next task"
On Error GoTo 0
End Sub

Private Function RunSearchBatchSerial(tasks As Collection, wsh As Object) As Long
Dim n As Long: n = tasks.count
Dim i As Long, successCount As Long
Dim a As Variant
Dim currLabel As String, currDesc As String

For i = 1 To n
a = tasks(i)
currDesc = CStr(a(3))
If UBound(a) >= 4 Then currLabel = CStr(a(4)) Else currLabel = "Search"

SetSearchStatus currLabel, currDesc & " (" & i & "/" & n & ")"
If PrintSearchToPDF(CStr(a(0)), CStr(a(1)), wsh, CLng(a(2))) Then
successCount = successCount + 1
End If
If bAbort Then Exit For
Next i

RunSearchBatchSerial = successCount
End Function

' ---- Single-task search helpers ----
' Used by the interactive fallback path and anywhere else we just
' want to run one search synchronously. The parallel dispatcher
' above drives Edge directly.
Function PrintSearchToPDF(query As String, savePath As String, wsh As Object, _
Optional PageNum As Long = 1) As Boolean
If USE_HEADLESS Then
PrintSearchToPDF = PrintSearchToPDF_Headless(query, savePath, PageNum, wsh, 0)
Else
PrintSearchToPDF = PrintSearchToPDF_Interactive(query, savePath, wsh, PageNum)
End If
End Function

' Synchronous single-shot headless run. Only used by the fallback
' paths - the parallel dispatcher talks to Edge directly so it
' can keep several workers busy at once.
Private Function PrintSearchToPDF_Headless(query As String, _
savePath As String, _
ByVal PageNum As Long, _
wsh As Object, _
ByVal workerIdx As Long) As Boolean
On Error GoTo FuncFail

Dim cmd As String

On Error Resume Next
If Dir(savePath) <> "" Then Kill savePath
On Error GoTo FuncFail

cmd = BuildHeadlessEdgeCmd(query, savePath, PageNum, workerIdx)

' Synchronous when called from the single-task path.
' Parallel dispatch calls BuildHeadlessEdgeCmd directly and uses Run False.
wsh.Run cmd, 0, True

Dim resultSize As Long
If Dir(savePath) <> "" Then resultSize = FileLen(savePath)

If resultSize < CAPTCHA_SIZE_HINT And resultSize > MIN_PDF_SIZE_BYTES Then
Debug.Print "WARN: small headless PDF (" & resultSize & " B) - possible CAPTCHA: " & savePath
End If

PrintSearchToPDF_Headless = (resultSize > MIN_PDF_SIZE_BYTES)
Exit Function
FuncFail:
PrintSearchToPDF_Headless = False
End Function

' Builds the command line for one headless Edge instance.
' workerIdx picks a unique --user-data-dir so parallel Edge
' processes each have their own profile and don't fight over
' a single profile lock.
Private Function BuildHeadlessEdgeCmd(ByVal query As String, _
ByVal savePath As String, _
ByVal PageNum As Long, _
ByVal workerIdx As Long) As String
Dim baseURL As String, browserExe As String, profilePath As String
Dim s As String

baseURL = SearchURL(query, PageNum)

browserExe = GetEdgePath()
profilePath = GetWorkerProfilePath(workerIdx)

' Flag set tuned for a no-GPU VDI. Headers/footers are left enabled
' on purpose so the PDF shows the date, URL and page number for audit.
'
' v3.8 - the --user-agent override was REMOVED here, deliberately.
' It was pinned to "Chrome/131 ... Edg/131", which caused two
' problems that made us easier to spot, not harder:
'
'   1. Stale version. Edge is far past 131 by now, so we were
'      announcing a browser build that's long out of support -
'      unusual enough on its own to be worth scoring against.
'   2. Client Hints mismatch. Chromium derives its Sec-CH-UA
'      headers from the REAL build and --user-agent does not
'      update them. So the UA header claimed 131 while the
'      Sec-CH-UA headers sent the actual installed version on the
'      very same request - a flat self-contradiction that's
'      trivial to check for and that no genuine browser produces.
'
' Sending no override at all means Edge presents its real, current,
' internally consistent identity. That is strictly better than any
' hand-maintained UA string, and it can never go stale.
s = """" & browserExe & """"
s = s & " --headless=new"
s = s & " --disable-gpu"
' Spawn-reduction flags for the 2-vCPU VDI. A headless launch normally
' forks 12-23 child processes (zygote helpers, crashpad handler, extra
' renderers) that pile up and starve the CPU - the root cause of the slow
' edgeStart times and the "NO FILE EVER" launch hangs. These cut the
' process footprint at the source; none affect the rendered PDF:
'   --no-zygote            : no fork-a-helper-per-tab model
'   --disable-crash-reporter: no crashpad_handler processes
'   --renderer-process-limit=1 : one renderer (plenty for one search page)
s = s & " --no-zygote"
s = s & " --disable-crash-reporter"
s = s & " --renderer-process-limit=1"
s = s & " --disable-blink-features=AutomationControlled"
s = s & " --disable-extensions"
s = s & " --window-size=1920,1080"
' --lang drives navigator.languages; --accept-lang drives the
' Accept-Language header. Setting only the latter (as before) left
' the two disagreeing, which is itself a checked signal.
s = s & " --lang=en-US"
s = s & " --accept-lang=""en-US,en;q=0.9"""
s = s & " --user-data-dir=""" & profilePath & """"
s = s & " --no-first-run"
s = s & " --no-default-browser-check"
s = s & " --disable-logging --log-level=3"
s = s & " --disable-background-networking"
s = s & " --disable-sync"
s = s & " --disable-default-apps"
s = s & " --disable-component-update"
s = s & " --disable-client-side-phishing-detection"
s = s & " --metrics-recording-only"
s = s & " --mute-audio"
s = s & " --hide-scrollbars"
s = s & " --no-pings"
s = s & " --print-to-pdf=""" & savePath & """"
s = s & " """ & baseURL & """"

BuildHeadlessEdgeCmd = s
End Function

' Profile dir name for a worker slot. Doubles as the unique string
' the orphan-killer matches on in a process command line.
Private Function GetWorkerProfileName(ByVal workerIdx As Long) As String
GetWorkerProfileName = "OSINT_EdgeWorker_" & workerIdx
End Function

Private Function GetWorkerProfilePath(ByVal workerIdx As Long) As String
GetWorkerProfilePath = Environ("LOCALAPPDATA") & "\" & GetWorkerProfileName(workerIdx)
End Function

' Inserts a suffix just before the file extension so a flagged PDF
' ("..._Name.pdf" -> "..._Name_CAPTCHA_UNRESOLVED.pdf") is
' visually unmistakable in the case folder and can never collide
' with the plain expected filename a downstream success-check
' looks for.
Private Function FlagPathWithSuffix(ByVal originalPath As String, ByVal suffix As String) As String
Dim dotPos As Long
dotPos = InStrRev(originalPath, ".")
If dotPos > 0 Then
FlagPathWithSuffix = Left$(originalPath, dotPos - 1) & suffix & Mid$(originalPath, dotPos)
Else
FlagPathWithSuffix = originalPath & suffix
End If
End Function

' Kill any msedge.exe whose command line references this worker's
' profile dir (OSINT_EdgeWorker_<idx>) - every worker's when workerIdx is
' -1 (v4.5: one WMI scan for both, where both are cleared). Called after a
' timeout so the worker's user-data-dir lock is released and the next task
' can re-use the slot cleanly. Mid-pass it stays per worker: a scan for
' both would end the other worker's search. Uses WMI, which is available
' on locked-down VDIs without admin rights; if WMI is blocked we just fall
' through.
'
Private Sub KillEdgeWorkerProcesses(ByVal workerIdx As Long)
On Error Resume Next
Dim wmi As Object, procs As Object, p As Object
Dim cmdLine As String, k As Long, hit As Boolean
Dim killed As Long

Set wmi = GetObject("winmgmts:\\.\root\cimv2")
If wmi Is Nothing Then Exit Sub

Set procs = wmi.ExecQuery( _
"SELECT ProcessId, CommandLine FROM Win32_Process " & _
"WHERE Name = 'msedge.exe'")
If procs Is Nothing Then Exit Sub

killed = 0
For Each p In procs
cmdLine = ""
cmdLine = CStr(p.CommandLine)
hit = False
If Len(cmdLine) > 0 Then
For k = 0 To MAX_PARALLEL - 1
If workerIdx < 0 Or k = workerIdx Then
If InStr(1, cmdLine, GetWorkerProfileName(k), vbTextCompare) > 0 Then hit = True
End If
Next k
End If
If hit Then
p.Terminate
killed = killed + 1
End If
Next p

If killed > 0 Then
LogStep "  KILL " & IIf(workerIdx < 0, "all workers", "w" & workerIdx) & _
" - terminated " & killed & " orphan msedge.exe process(es)"
End If
End Sub

' ==================================================================
' Worker Edge, closed the way a user closes it (v4.2)
' ==================================================================
' Edge writes its cookies - the privacy page accepted, a solved CAPTCHA -
' to the profile when it closes normally, and otherwise only every 30
' seconds. Ending it by force (KillEdgeWorkerProcesses) loses anything
' newer, so the solve windows, and windows left open at the start of a
' run, are closed through these instead.

' Process ids of every msedge.exe running on a worker profile (visible or
' headless) - or on worker workerIdx's only (v4.10). One WMI query, about a
' second: used around the solve windows and at the start of a run, never
' per search.
Private Function WorkerEdgePids(Optional ByVal workerIdx As Long = -1) As Collection
Dim pids As New Collection
Dim wmi As Object, procs As Object, p As Object
Dim cmdLine As String, k As Long
Set WorkerEdgePids = pids
On Error Resume Next
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
If wmi Is Nothing Then Exit Function
Set procs = wmi.ExecQuery( _
"SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'msedge.exe'")
If procs Is Nothing Then Exit Function
For Each p In procs
cmdLine = ""
cmdLine = CStr(p.CommandLine)
For k = 0 To MAX_PARALLEL - 1
If workerIdx < 0 Or k = workerIdx Then
If InStr(1, cmdLine, GetWorkerProfileName(k), vbTextCompare) > 0 Then
pids.Add CLng(p.ProcessId)
Exit For
End If
End If
Next k
Next p
End Function

' Asks each visible window of these processes to close, as its X button
' would (WM_CLOSE), so Edge shuts down normally. Returns how many.
Private Function PostCloseToWindowsOf(ByVal pids As Collection) As Long
#If VBA7 Then
Dim h As LongPtr, wins() As LongPtr
#Else
Dim h As Long, wins() As Long
#End If
Dim winCount As Long, pid As Long, p As Variant, k As Long
On Error Resume Next
If pids Is Nothing Then Exit Function
If pids.count = 0 Then Exit Function
ReDim wins(0 To 63)
h = FindWindowEx(0, 0, "Chrome_WidgetWin_1", vbNullString)
Do While h <> 0 And winCount < 64
If IsWindowVisible(h) <> 0 Then
pid = 0
GetWindowThreadProcessId h, pid
For Each p In pids
If CLng(p) = pid Then
wins(winCount) = h
winCount = winCount + 1
Exit For
End If
Next p
End If
h = FindWindowEx(0, h, "Chrome_WidgetWin_1", vbNullString)
Loop
' Listed first and closed after, so a window going away can't cut the
' walk short.
For k = 0 To winCount - 1
PostMessage wins(k), WM_CLOSE, 0, 0
Next k
PostCloseToWindowsOf = winCount
End Function

' Closes every worker Edge the way a user would and waits for it to go:
' visible windows are asked to close, then up to waitSec for the
' processes to exit - waitNoWindowSec when none had a window (headless
' leftovers, or windows the analyst already closed while Edge is still
' shutting down). Whatever is left after that is ended by force.
Private Sub CloseWorkerBrowsers(ByVal waitSec As Long, ByVal waitNoWindowSec As Long, _
ByVal tag As String)
Dim pids As Collection, asked As Long, limitSec As Long, startT As Date
On Error Resume Next
Set pids = WorkerEdgePids()
If pids.count = 0 Then Exit Sub
asked = PostCloseToWindowsOf(pids)
If asked > 0 Then limitSec = waitSec Else limitSec = waitNoWindowSec
LogStep tag & ": " & pids.count & " worker Edge process(es) running, " & asked & _
" window(s) asked to close - waiting up to " & limitSec & "s for a normal exit"
startT = Now
Do
SmartWait 1, True
Set pids = WorkerEdgePids()
If pids.count = 0 Then Exit Do
If DateDiff("s", startT, Now) >= limitSec Then Exit Do
Loop
If pids.count = 0 Then
LogStep tag & ": worker Edge closed normally after " & DateDiff("s", startT, Now) & "s"
Else
KillEdgeWorkerProcesses -1
SmartWait 1, True
LogStep tag & ": " & pids.count & " worker Edge process(es) still running after " & _
limitSec & "s - ended by force"
End If
End Sub

' Waits up to maxSec for every worker Edge process to be gone, then ends
' what is left by force (v4.10). An Edge started on a profile whose last
' Edge hasn't finished exiting opens no window: it hands its address to
' that Edge, or finds the profile in use and quits.
Private Sub WaitWorkerEdgeGone(ByVal maxSec As Long, ByVal tag As String)
Dim startT As Date, pids As Collection
On Error Resume Next
startT = Now
Set pids = WorkerEdgePids()
If pids.count = 0 Then Exit Sub
Do
SmartWait 1, True
Set pids = WorkerEdgePids()
If pids.count = 0 Then
LogStep tag & ": worker Edge gone after " & DateDiff("s", startT, Now) & "s"
Exit Sub
End If
Loop While DateDiff("s", startT, Now) < maxSec
KillEdgeWorkerProcesses -1
SmartWait 1, True
LogStep tag & ": " & pids.count & " worker Edge process(es) still running after " & _
maxSec & "s - ended by force again"
End Sub

' Opens worker w's profile as a visible Edge window at url: a solve window
' (v4.10, from DoHumanCaptchaSolve). Edge is asked not to offer "Restore
' pages" in it - the headless Edge ended by force before it leaves the
' profile marked as closed unexpectedly.
Private Sub OpenSolveWindow(wsh As Object, ByVal edgeExe As String, ByVal w As Long, _
ByVal url As String)
On Error Resume Next
wsh.Run """" & edgeExe & """" & _
" --user-data-dir=""" & GetWorkerProfilePath(w) & """" & _
" --no-first-run --no-default-browser-check --disable-sync --hide-crash-restore-bubble" & _
" --window-size=1000,800" & _
" --window-position=" & (w * 90) & ",60" & _
" """ & url & """", 1, False   ' 1 = visible window
If Err.Number <> 0 Then
LogStep "HUMAN-SOLVE: w" & w & " window couldn't be started (error " & Err.Number & ")"
End If
End Sub

' Waits up to SOLVE_WINDOW_WAIT_SEC for each worker's solve window to show
' (v4.10). isOpen(w) is set once w's window has been seen and stays set, so
' a window the analyst closes early still counts. Returns how many have
' shown; -1 when it can't tell (WMI blocked).
Private Function WaitSolveWindows(ByRef isOpen() As Boolean) As Long
Dim startT As Date, k As Long
startT = Now
Do
SmartWait 1, True
k = WorkerWindowsOpen(isOpen)
If k < 0 Or k >= MAX_PARALLEL Then Exit Do
If DateDiff("s", startT, Now) >= SOLVE_WINDOW_WAIT_SEC Then Exit Do
Loop
WaitSolveWindows = k
End Function

' Marks the worker profiles that have a visible Edge window (v4.10):
' isOpen(w) - dimensioned 0 To MAX_PARALLEL - 1 by the caller - is set for
' each, and left set from earlier calls. Returns how many are set; -1 when
' it can't tell (WMI blocked). One WMI query maps each worker Edge process
' to its profile; the visible top-level Edge windows are then matched to
' those processes.
Private Function WorkerWindowsOpen(ByRef isOpen() As Boolean) As Long
#If VBA7 Then
Dim h As LongPtr
#Else
Dim h As Long
#End If
Dim pidList() As Long, pidWorker() As Long, pidCount As Long
Dim k As Long, pid As Long, j As Long, opened As Long, guard As Long
pidCount = WorkerPidMap(pidList, pidWorker)
If pidCount < 0 Then
WorkerWindowsOpen = -1
Exit Function
End If
On Error Resume Next
h = FindWindowEx(0, 0, "Chrome_WidgetWin_1", vbNullString)
Do While h <> 0 And guard < 1000
guard = guard + 1
If IsWindowVisible(h) <> 0 Then
pid = 0
GetWindowThreadProcessId h, pid
For j = 0 To pidCount - 1
If pidList(j) = pid Then
isOpen(pidWorker(j)) = True
Exit For
End If
Next j
End If
h = FindWindowEx(0, h, "Chrome_WidgetWin_1", vbNullString)
Loop
For k = 0 To MAX_PARALLEL - 1
If isOpen(k) Then opened = opened + 1
Next k
WorkerWindowsOpen = opened
End Function

' The worker Edge processes, from one WMI query (v4.11): pidList(k) and the
' worker it runs on, pidWorker(k). Returns how many; -1 when WMI is blocked.
Private Function WorkerPidMap(ByRef pidList() As Long, ByRef pidWorker() As Long) As Long
Dim wmi As Object, procs As Object, p As Object
Dim cmdLine As String, k As Long, n As Long
ReDim pidList(0 To 255)
ReDim pidWorker(0 To 255)
WorkerPidMap = -1
On Error Resume Next
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
If wmi Is Nothing Then Exit Function
Set procs = wmi.ExecQuery( _
"SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'msedge.exe'")
If procs Is Nothing Then Exit Function
For Each p In procs
cmdLine = ""
cmdLine = CStr(p.CommandLine)
For k = 0 To MAX_PARALLEL - 1
If InStr(1, cmdLine, GetWorkerProfileName(k), vbTextCompare) > 0 Then
If n <= 255 Then
pidList(n) = CLng(p.ProcessId)
pidWorker(n) = k
n = n + 1
End If
Exit For
End If
Next k
Next p
WorkerPidMap = n
End Function

' What the "I'm not a robot" windows show, read from their titles before
' the analyst is asked anything (v4.11). 1 = every window went straight to
' Google's results (held 2s); 2 = one shows a check - Google's privacy
' page, or an address as the title (the robot page has one; a page still
' loading has one for a moment) held SOLVE_CHECK_TITLE_SEC; 0 = can't tell
' within SOLVE_READ_SEC, or WMI is blocked. A check once seen settles it -
' the analyst may clear it straight away, and the window then shows
' results - and a window that closes keeps what it last showed. how gets
' each window's state and how long it held, for the log: never the titles,
' which hold the search.
Private Function ReadRobotWindows(ByRef isOpen() As Boolean, ByRef how As String) As Long
Dim pidList() As Long, pidWorker() As Long, pidCount As Long
Dim st() As Long, since() As Date, cur() As Long
Dim startT As Date, w As Long, held As Long, verdict As Long, allResults As Boolean
how = ""
pidCount = WorkerPidMap(pidList, pidWorker)
If pidCount <= 0 Then
how = "can't read them (WMI blocked, or no window's Edge found)"
Exit Function
End If
ReDim st(0 To MAX_PARALLEL - 1)
ReDim since(0 To MAX_PARALLEL - 1)
For w = 0 To MAX_PARALLEL - 1
st(w) = -1
Next w
startT = Now
Do
SolveWindowStates pidList, pidWorker, pidCount, cur
allResults = True
For w = 0 To MAX_PARALLEL - 1
If isOpen(w) Then
If cur(w) >= 0 And cur(w) <> st(w) Then
st(w) = cur(w)
since(w) = Now
End If
held = 0
If st(w) >= 0 Then held = DateDiff("s", since(w), Now)
If st(w) = 2 Then verdict = 2
If st(w) = 3 And held >= SOLVE_CHECK_TITLE_SEC Then verdict = 2
If st(w) <> 1 Or held < 2 Then allResults = False
End If
Next w
If verdict = 0 And allResults Then verdict = 1
If verdict <> 0 Then Exit Do
If DateDiff("s", startT, Now) >= SOLVE_READ_SEC Then Exit Do
SmartWait 1, True
Loop
ReadRobotWindows = verdict
For w = 0 To MAX_PARALLEL - 1
If isOpen(w) Then
If st(w) < 0 Then
how = how & IIf(how = "", "", ", ") & "w" & w & " no title read"
Else
how = how & IIf(how = "", "", ", ") & "w" & w & " " & _
Choose(st(w) + 1, "other page", "results", "privacy page", "address title") & _
" " & DateDiff("s", since(w), Now) & "s"
End If
End If
Next w
End Function

' Each worker's solve window, by its title (v4.11): cur(w) is -1 when no
' Edge window of that worker is seen, else SolveTitleState of the title.
' Two windows on one profile: a check counts over results, and results
' over anything else.
Private Sub SolveWindowStates(ByRef pidList() As Long, ByRef pidWorker() As Long, _
ByVal pidCount As Long, ByRef cur() As Long)
#If VBA7 Then
Dim h As LongPtr
#Else
Dim h As Long
#End If
Dim pid As Long, j As Long, w As Long, s As Long, guard As Long, ttl As String
ReDim cur(0 To MAX_PARALLEL - 1)
For w = 0 To MAX_PARALLEL - 1
cur(w) = -1
Next w
On Error Resume Next
h = FindWindowEx(0, 0, "Chrome_WidgetWin_1", vbNullString)
Do While h <> 0 And guard < 1000
guard = guard + 1
If IsWindowVisible(h) <> 0 Then
pid = 0
GetWindowThreadProcessId h, pid
For j = 0 To pidCount - 1
If pidList(j) = pid Then
ttl = WindowTitleText(h)
' The browser window itself: Edge's bubbles don't end in "Edge".
If InStr(1, ttl, "Edge", vbTextCompare) > 0 Then
w = pidWorker(j)
s = SolveTitleState(ttl)
If cur(w) < 0 Or s = 2 Or (s = 3 And cur(w) <> 2) Or (s = 1 And cur(w) = 0) Then cur(w) = s
End If
Exit For
End If
Next j
End If
h = FindWindowEx(0, h, "Chrome_WidgetWin_1", vbNullString)
Loop
End Sub

' What a solve window's title says its page is (v4.11): 1 = Google's
' results ("<search> - Google Search": the searches ask for English),
' 2 = Google's privacy page ("Before you continue..."), 3 = an address
' ("https://www.google...") - the robot page's title, or a page still
' loading - and 0 = anything else.
Private Function SolveTitleState(ByVal ttl As String) As Long
Dim low As String
low = LCase$(ttl)
If InStr(low, "before you continue") > 0 Then
SolveTitleState = 2
ElseIf Left$(low, 4) = "http" And InStr(low, "google.") > 0 Then
SolveTitleState = 3
ElseIf InStr(low, " - google search") > 0 Then
SolveTitleState = 1
End If
End Function

' A worker profile's cookie file - size and time saved - for the log
' around the solve windows: did what was done there reach the disk?
Private Function CookieStoreStamp(ByVal workerIdx As Long) As String
Dim p As String
CookieStoreStamp = "no cookie file"
p = GetWorkerProfilePath(workerIdx) & "\Default\Network\Cookies"
On Error Resume Next
If Len(Dir(p, vbHidden Or vbSystem)) = 0 Then Exit Function
CookieStoreStamp = Format$(FileLen(p), "#,##0") & " B, saved " & Format$(FileDateTime(p), "hh:nn:ss")
End Function

' True when worker w's profile is free for a new Edge: the Edge of its
' last search has exited, so the "lockfile" Edge keeps in the profile
' folder while it runs is gone. If it is still there: wait, up to
' PROFILE_RELEASE_WAIT_SEC from the first check that found it, then end
' that Edge by force; a lockfile still there on the check after that is
' stale, and the search goes ahead anyway.
Private Function WorkerProfileReady(ByVal w As Long, ByRef waitSince() As Date, _
ByRef forced() As Boolean) As Boolean
Dim held As Boolean
On Error Resume Next
held = (Len(Dir(GetWorkerProfilePath(w) & "\lockfile", vbHidden Or vbSystem)) > 0)
On Error GoTo 0
If Not held Or forced(w) Then
If held Then LogStep "  PROFILE w" & w & ": lockfile still there after its Edge was ended - going ahead"
waitSince(w) = #12:00:00 AM#
forced(w) = False
WorkerProfileReady = True
Exit Function
End If
If waitSince(w) = #12:00:00 AM# Then
waitSince(w) = Now
ElseIf DateDiff("s", waitSince(w), Now) >= PROFILE_RELEASE_WAIT_SEC Then
KillEdgeWorkerProcesses w
forced(w) = True
LogStep "  PROFILE w" & w & ": the last search's Edge was still running " & _
PROFILE_RELEASE_WAIT_SEC & "s on - ended it"
End If
End Function

' Logs the Edge policies that throw cookies away - and with them the
' privacy page accepted in the windows: DefaultCookiesSetting 2 (no
' cookies) or 4 (cookies last only until Edge closes),
' ClearBrowsingDataOnExit, ForceEphemeralProfiles, and google or "*" in
' CookiesSessionOnlyForUrls / CookiesBlockedForUrls. Registry reads only.
Private Sub LogEdgeCookiePolicies()
Dim wsh As Object, roots As Variant, polNames As Variant, lists As Variant
Dim r As Variant, nm As Variant, lst As Variant
Dim v As Variant, found As String, k As Long
On Error Resume Next
m_edgeDropsCookies = False
Set wsh = CreateObject("WScript.Shell")
If wsh Is Nothing Then Exit Sub
roots = Array("HKLM\SOFTWARE\Policies\Microsoft\Edge\", "HKCU\SOFTWARE\Policies\Microsoft\Edge\")
polNames = Array("DefaultCookiesSetting", "ClearBrowsingDataOnExit", "ForceEphemeralProfiles")
lists = Array("CookiesSessionOnlyForUrls", "CookiesBlockedForUrls")
For Each r In roots
For Each nm In polNames
Err.Clear
v = Empty
v = wsh.RegRead(CStr(r) & CStr(nm))
If Err.Number = 0 Then
found = found & " " & Left$(CStr(r), 4) & ":" & CStr(nm) & "=" & CStr(v)
If CStr(nm) = "DefaultCookiesSetting" Then
If CStr(v) = "2" Or CStr(v) = "4" Then m_edgeDropsCookies = True
ElseIf CStr(v) = "1" Then
m_edgeDropsCookies = True
End If
End If
Next nm
For Each lst In lists
For k = 1 To 10
Err.Clear
v = Empty
v = wsh.RegRead(CStr(r) & CStr(lst) & "\" & k)
If Err.Number <> 0 Then Exit For
found = found & " " & Left$(CStr(r), 4) & ":" & CStr(lst) & "\" & k & "=" & CStr(v)
If InStr(1, CStr(v), "google", vbTextCompare) > 0 Or Trim$(CStr(v)) = "*" Then m_edgeDropsCookies = True
Next k
Next lst
Next r
If found = "" Then found = " none of DefaultCookiesSetting, ClearBrowsingDataOnExit, " & _
"ForceEphemeralProfiles, CookiesSessionOnlyForUrls or CookiesBlockedForUrls is set"
If m_edgeDropsCookies Then found = found & " - Edge throws cookies away, so Google's " & _
"privacy page accepted in the windows can't be kept"
LogStep "EDGE POLICY:" & found
End Sub

' ==================================================================
' Google's privacy page in a saved PDF (v4.2)
' ==================================================================

' A whole file as bytes; False if it can't be read just now (Edge may
' still be writing it).
Private Function ReadFileBytes(ByVal path As String, ByRef b() As Byte) As Boolean
Dim f As Integer, n As Long
On Error GoTo CannotRead
f = FreeFile
Open path For Binary Access Read Shared As #f
n = LOF(f)
If n > 0 Then
ReDim b(0 To n - 1)
Get #f, 1, b
ReadFileBytes = True
End If
Close #f
f = 0
Exit Function
CannotRead:
Resume CloseUp
CloseUp:
On Error Resume Next
If f <> 0 Then Close #f
ReadFileBytes = False
End Function

' Which of the privacy page's markers these PDF bytes carry ("" = none),
' searched byte for byte (InStrB), so no code page is involved.
Private Function ConsentMarkersIn(ByRef b() As Byte) As String
Dim s As String, marks As Variant, m As Variant, found As String
s = b
marks = Array("consent.google.com", "utm_source=ucb")
For Each m In marks
If InStrB(1, s, StrConv(CStr(m), vbFromUnicode)) > 0 Then
If found <> "" Then found = found & ", "
found = found & CStr(m)
End If
Next m
ConsentMarkersIn = found
End Function

' What a saved PDF shows of Google's privacy page, read from the file
' alone (no Edge launch): "" = nothing (or the check is off -
' CONSENT_DETECT_ENABLED), "?" = the file can't be read just now, else
' the signs it carries: "title" (it is titled "Before you continue...",
' so it IS the privacy page) and/or "links: ..." (the privacy page's
' links). titleHit says whether the title was one of them. Both together
' show the links do mark the privacy page, for the rest of the run.
Private Function PdfPrivacyEvidence(ByVal pdfPath As String, ByRef titleHit As Boolean) As String
Dim b() As Byte, links As String, ev As String
titleHit = False
If Not CONSENT_DETECT_ENABLED Then Exit Function
If Not ReadFileBytes(pdfPath, b) Then
PdfPrivacyEvidence = "?"
Exit Function
End If
titleHit = TitleIsPrivacyPage(PdfTitleOf(b))
links = ConsentMarkersIn(b)
If titleHit And links <> "" Then
If Not m_linksConfirmed Then LogStep "PRIVACY CHECK: a page titled as Google's privacy " & _
"page also carries its links - link matches confirmed for this run"
m_linksConfirmed = True
m_linksRefuted = False
End If
If titleHit Then ev = "title"
If links <> "" Then
If titleHit Then ev = ev & " + "
ev = ev & "links: " & links
End If
PdfPrivacyEvidence = ev
End Function

' True when that evidence means the privacy page: always with the title;
' with the links alone, unless the analyst said this run that the page
' didn't show when they matched (m_linksRefuted).
Private Function EvidenceIsPrivacyPage(ByVal ev As String, ByVal titleHit As Boolean) As Boolean
If ev = "" Or ev = "?" Then Exit Function
EvidenceIsPrivacyPage = titleHit Or Not m_linksRefuted
End Function

' Google's privacy page is titled "Before you continue to Google" (with
' hl=en; "...to Google Search" on some versions); a results page is
' "<search> - Google Search", so a search that happens to start with
' those words doesn't count.
Private Function TitleIsPrivacyPage(ByVal title As String) As Boolean
Dim low As String
low = LCase$(Trim$(Replace(title, ChrW(160), " ")))
If Right$(low, 16) = " - google search" Then Exit Function
TitleIsPrivacyPage = (Left$(low, 19) = "before you continue")
End Function

' The page title Edge wrote into a PDF - its first /Title, as "(...)"
' with backslash escapes, or as "<FEFF...>" (UTF-16 hex) when it has
' accents - or "" if there is none. Titles hold the search, so they are
' only tested here, never written to the log.
Private Function PdfTitleOf(ByRef b() As Byte) As String
Dim s As String, p As Long, i As Long, last As Long, depth As Long
Dim c As Long, v As Long, k As Long, out As String, hx As String
On Error GoTo Done
s = b
p = InStrB(1, s, StrConv("/Title", vbFromUnicode))
If p = 0 Then GoTo Done
last = UBound(b)
i = p + 5                               ' the byte after "/Title"
Do While i <= last
If b(i) <> 32 And b(i) <> 13 And b(i) <> 10 And b(i) <> 9 Then Exit Do
i = i + 1
Loop
If i > last Then GoTo Done
If b(i) = 40 Then                       ' ( literal string )
depth = 1
i = i + 1
Do While i <= last And Len(out) < 400
c = b(i)
If c = 92 Then                      ' backslash escape
i = i + 1
If i > last Then Exit Do
c = b(i)
Select Case c
Case 110: out = out & vbLf
Case 114: out = out & vbCr
Case 116: out = out & vbTab
Case 98, 102, 10, 13                ' \b \f, and a line break (continuation)
Case 48 To 55                       ' \ddd, octal
v = c - 48
k = 1
Do While k < 3 And i < last
If b(i + 1) < 48 Or b(i + 1) > 55 Then Exit Do
i = i + 1
v = v * 8 + (b(i) - 48)
k = k + 1
Loop
out = out & Chr$(v And 255)
Case Else: out = out & Chr$(c)      ' \( \) \\
End Select
ElseIf c = 40 Then
depth = depth + 1
out = out & "("
ElseIf c = 41 Then
depth = depth - 1
If depth = 0 Then Exit Do
out = out & ")"
Else
out = out & Chr$(c)
End If
i = i + 1
Loop
ElseIf b(i) = 60 Then                   ' <hex string>
i = i + 1
Do While i <= last And Len(hx) < 1600
c = b(i)
If c = 62 Then Exit Do
If (c >= 48 And c <= 57) Or (c >= 65 And c <= 70) Or (c >= 97 And c <= 102) Then hx = hx & Chr$(c)
i = i + 1
Loop
If Len(hx) Mod 2 = 1 Then hx = hx & "0"
If UCase$(Left$(hx, 4)) = "FEFF" Then   ' UTF-16, big-endian
For k = 5 To Len(hx) - 3 Step 4
out = out & ChrW(HexValue(Mid$(hx, k, 4)))
Next k
Else
For k = 1 To Len(hx) - 1 Step 2
out = out & Chr$(HexValue(Mid$(hx, k, 2)))
Next k
End If
End If
Done:
PdfTitleOf = out
End Function

' A string of hex digits as a number ("00FC" -> 252).
Private Function HexValue(ByVal h As String) As Long
Dim k As Long, c As Long
For k = 1 To Len(h)
c = Asc(UCase$(Mid$(h, k, 1)))
If c >= 65 Then c = c - 55 Else c = c - 48
HexValue = HexValue * 16 + c
Next k
End Function

' True when a saved PDF is Google's "I'm not a robot" page - its "unusual
' traffic" CAPTCHA (v4.4). That page is titled with the address of the
' search it stopped ("https://www.google.com/search?q=..."); a results page
' - and the "Verifying your request" page, which sits in the results page -
' is titled with the search itself. Read from the file alone, no Edge
' launch; only the start of the title is tested (it holds the search, so it
' is never logged). If Google titles the page some other way, it only means
' no solve windows: the search is still retried and offered for the Visible
' re-run at the end of the run.
Private Function PdfIsRobotCheck(ByVal pdfPath As String) As Boolean
Dim b() As Byte, low As String
If Not ReadFileBytes(pdfPath, b) Then Exit Function
low = LCase$(Trim$(PdfTitleOf(b)))
If Left$(low, 4) <> "http" Then Exit Function
If InStr(low, "google.") = 0 Then Exit Function
PdfIsRobotCheck = (InStr(low, "/search") > 0 Or InStr(low, "/sorry") > 0)
End Function

' True if a saved PDF is Google's privacy page rather than results.
Private Function PdfIsConsentPage(ByVal pdfPath As String) As Boolean
Dim ev As String, titleHit As Boolean
ev = PdfPrivacyEvidence(pdfPath, titleHit)
PdfIsConsentPage = EvidenceIsPrivacyPage(ev, titleHit)
End Function

' True when a saved PDF holds no Google results page (v4.9): no link to a
' search result and none of Google's search tabs (Images, Videos, News...).
' Google's "Verifying your request" page sits under the results page's
' search box with no tabs, and can print over 100 KB (dark mode, background
' graphics) - it was passing the size test; its "I'm not a robot" page has
' no links at all. A page Google found nothing for ("did not match any
' documents", or an empty page 2) still has its tabs, so it isn't one.
' False when the file can't be read, or wasn't written by Edge's own PDF
' writer - Microsoft Print to PDF writes no links into the file, so such a
' PDF is judged by its size alone, as before.
Private Function PdfIsCheckPage(ByVal pdfPath As String) As Boolean
    Dim b() As Byte, resultLinks As Long, tabLinks As Long
    On Error GoTo Done
    If Not ReadFileBytes(pdfPath, b) Then Exit Function
    If Not PdfFromEdgeWriter(b) Then Exit Function
    PdfLinkCounts b, resultLinks, tabLinks, True
    PdfIsCheckPage = (resultLinks = 0 And tabLinks = 0)
Done:
End Function

' True when PDF bytes come from Edge's own PDF writer (Skia, as in Chrome):
' the headless searches and Edge's "Save as PDF" (v4.9). Only those carry
' the page's links.
Private Function PdfFromEdgeWriter(ByRef b() As Byte) As Boolean
    Dim s As String
    s = b
    PdfFromEdgeWriter = (InStrB(1, s, StrConv("/Producer (Skia/PDF", vbFromUnicode)) > 0)
End Function

' Counts the links in PDF bytes ("/URI (...)", as Edge writes them) that go
' to a search result and those that are Google's search tabs (v4.9).
' stopAtFirst: stop at the first of either - enough to know it is a results
' page. A tab's address holds the whole search (500+ characters), so each
' address is read to its closing ")", however long.
Private Sub PdfLinkCounts(ByRef b() As Byte, ByRef resultLinks As Long, ByRef tabLinks As Long, _
    Optional ByVal stopAtFirst As Boolean = False)
    Dim s As String, pat As String, p As Long, q As Long, e As Long, k As Long, url As String
    resultLinks = 0
    tabLinks = 0
    s = b
    pat = StrConv("/URI (", vbFromUnicode)
    p = InStrB(1, s, pat)
    Do While p > 0
        q = p + LenB(pat)
        ' The closing ")": the first one not escaped with a backslash.
        e = q
        Do
            e = InStrB(e, s, ChrB$(41))
            If e = 0 Then Exit Sub
            k = e - 1
            Do While k >= q
                If b(k - 1) <> 92 Then Exit Do
                k = k - 1
            Loop
            If ((e - 1 - k) Mod 2) = 0 Then Exit Do
            e = e + 1
        Loop
        If e - q <= 16384 Then
            url = StrConv(MidB$(s, q, e - q), vbUnicode)
            If InStr(url, "\") > 0 Then url = PdfUnescape(url)
            If IsResultUrl(url) Then
                resultLinks = resultLinks + 1
            ElseIf IsSearchTabUrl(url) Then
                tabLinks = tabLinks + 1
            End If
            If stopAtFirst And resultLinks + tabLinks > 0 Then Exit Sub
        End If
        p = InStrB(e + 1, s, pat)
    Loop
End Sub

' A PDF string's text without its backslash escapes ("\)" -> ")").
Private Function PdfUnescape(ByVal s As String) As String
    Dim i As Long, c As String, plain As String
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" And i < Len(s) Then
            i = i + 1
            c = Mid$(s, i, 1)
        End If
        plain = plain & c
        i = i + 1
    Loop
    PdfUnescape = plain
End Function

' An http(s) address split into its host and the rest ("/path?query"), both
' lower case; False when it isn't one (v4.9).
Private Function SplitHttpUrl(ByVal url As String, ByRef host As String, ByRef rest As String) As Boolean
    Dim low As String, p As Long
    low = LCase$(url)
    If Left$(low, 8) = "https://" Then
        low = Mid$(low, 9)
    ElseIf Left$(low, 7) = "http://" Then
        low = Mid$(low, 8)
    Else
        Exit Function
    End If
    p = InStr(low, "/")
    If p > 0 Then
        host = Left$(low, p - 1)
        rest = Mid$(low, p)
    Else
        host = low
        rest = ""
    End If
    SplitHttpUrl = (host <> "")
End Function

' A link to a search result: http(s) to a host that isn't Google's own, or
' Google's "/url?" redirect to one (v4.9).
Private Function IsResultUrl(ByVal url As String) As Boolean
    Dim host As String, rest As String
    If Not SplitHttpUrl(url, host, rest) Then Exit Function
    If IsGoogleHost(host) Then
        IsResultUrl = (Left$(rest, 5) = "/url?")
    Else
        IsResultUrl = True
    End If
End Function

' One of Google's search tabs (Images, Videos, News...): a link to Google's
' own /search with a tab setting, udm= or tbm= (v4.9). A results page has
' them even when Google found nothing; the "Verifying your request" page
' doesn't. Links back to the same search - page numbers, the Google logo,
' Sign in - carry no tab setting, so they don't count.
Private Function IsSearchTabUrl(ByVal url As String) As Boolean
    Dim host As String, rest As String
    If Not SplitHttpUrl(url, host, rest) Then Exit Function
    If Not IsGoogleHost(host) Then Exit Function
    If Left$(rest, 8) <> "/search?" Then Exit Function
    rest = "&" & Mid$(rest, 9)
    IsSearchTabUrl = (InStr(rest, "&udm=") > 0 Or InStr(rest, "&tbm=") > 0)
End Function

' True when a PDF ends with its "%%EOF" mark - Edge has finished writing it
' (v4.9). Only the last 1 KB is read.
Private Function PdfFileComplete(ByVal path As String) As Boolean
    Dim f As Integer, n As Long, k As Long, b() As Byte, s As String
    On Error GoTo CannotRead
    f = FreeFile
    Open path For Binary Access Read Shared As #f
    n = LOF(f)
    If n > 0 Then
        k = 1024
        If k > n Then k = n
        ReDim b(0 To k - 1)
        Get #f, n - k + 1, b
        s = b
        PdfFileComplete = (InStrB(1, s, StrConv("%%EOF", vbFromUnicode)) > 0)
    End If
    Close #f
    f = 0
    Exit Function
CannotRead:
    Resume CloseUp
CloseUp:
    On Error Resume Next
    If f <> 0 Then Close #f
    PdfFileComplete = False
End Function

' Google's own sites (v4.9): google.<tld> and its sub-sites (www, accounts,
' support, policies, consent, maps...), the .google domain, and the hosts its
' pages load from. YouTube isn't one - a video is a result.
Private Function IsGoogleHost(ByVal host As String) As Boolean
    Dim p As Long
    p = InStr(host, ":")
    If p > 0 Then host = Left$(host, p - 1)
    If Left$(host, 4) = "www." Then host = Mid$(host, 5)
    IsGoogleHost = (Left$(host, 7) = "google." Or InStr(host, ".google.") > 0 Or host = "google" Or _
        Right$(host, 7) = ".google" Or Right$(host, 11) = "gstatic.com" Or _
        Right$(host, 21) = "googleusercontent.com" Or Right$(host, 14) = "googleapis.com" Or _
        host = "g.co" Or host = "goo.gl")
End Function

' Pages in a PDF: the largest "/Count n" in it (the page tree's total).
Private Function PdfPageCount(ByRef b() As Byte) As Long
Dim s As String, pat As String, p As Long, q As Long, v As Long, best As Long
s = b
pat = StrConv("/Count ", vbFromUnicode)
p = InStrB(1, s, pat)
Do While p > 0
q = p - 1 + LenB(pat)
v = 0
Do While q <= UBound(b)
If b(q) < 48 Or b(q) > 57 Or v > 100000 Then Exit Do
v = v * 10 + (b(q) - 48)
q = q + 1
Loop
If v > best Then best = v
p = InStrB(p + 1, s, pat)
Loop
PdfPageCount = best
End Function

' Remembers a search that came back as the privacy page (each once).
Private Sub NoteConsentSearch(ByVal label As String, ByVal desc As String)
On Error Resume Next
If m_consentSearches Is Nothing Then Set m_consentSearches = New Collection
m_consentSearches.Add label & " - " & desc, label & "|" & desc
End Sub

Private Function ConsentSearchCount() As Long
If Not m_consentSearches Is Nothing Then ConsentSearchCount = m_consentSearches.count
End Function

' Up to maxItems lines "  - item", then "  ...and N more".
Private Function ListLines(ByVal items As Collection, ByVal maxItems As Long) As String
Dim k As Long, s As String
If items Is Nothing Then Exit Function
For k = 1 To items.count
If k > maxItems Then
s = s & vbCrLf & "  ...and " & (items.count - maxItems) & " more"
Exit For
End If
If k > 1 Then s = s & vbCrLf
s = s & "  - " & CStr(items(k))
Next k
ListLines = s
End Function

' The searches still on Google's privacy page after the run ("entity -
' search"): a CONSENT_FLAG_SUFFIX file on disk and no good result.
Private Function ConsentFlaggedSearches(ByVal tasks As Collection) As Collection
Dim c As New Collection, k As Long, task As Variant, hasFlag As Boolean
Set ConsentFlaggedSearches = c
If tasks Is Nothing Then Exit Function
On Error Resume Next
For k = 1 To tasks.count
task = tasks(k)
hasFlag = False
hasFlag = (Len(Dir(FlagPathWithSuffix(CStr(task(1)), CONSENT_FLAG_SUFFIX))) > 0)
If hasFlag Then
If Not TaskHasGoodResult(task) Then c.Add CStr(task(4)) & " - " & CStr(task(3))
End If
Next k
End Function

' What to tell the analyst about searches left on the privacy page.
Private Function ConsentAdvice() As String
If m_edgeDropsCookies Then
ConsentAdvice = "Edge on this machine is set by policy to throw cookies away, so " & _
"accepting Google's privacy page can't be kept between searches (EDGE POLICY " & _
"line in %TEMP%\osint_debug.log). Re-run these in Visible mode."
ElseIf m_consentSolves > 0 Then
ConsentAdvice = "The page came back even after it was accepted in the browser " & _
"windows, so the search browser isn't keeping it. Re-run these in Visible " & _
"mode; %TEMP%\osint_debug.log has the details."
Else
ConsentAdvice = "Accept Google's privacy page in both Profile Warm-Up windows, " & _
"close them, then re-run just these."
End If
End Function

' The kind of search a result file holds, from its name:
' "<case>_<alert>_Customer_9_Negative News 2.pdf" -> "Negative News",
' "..._Customer_4_Additional Address 2.pdf" -> "Additional Address" (flag
' suffix, page and address/phone/email numbering dropped - and the " p2" of
' names from before v4.8).
Private Function SearchKindOf(ByVal fileName As String) As String
Dim s As String, p As Long, tail As String, pass As Long
s = fileName
If LCase$(Right$(s, 4)) = ".pdf" Then s = Left$(s, Len(s) - 4)
s = Replace(s, CAPTCHA_FLAG_SUFFIX, "")
s = Replace(s, CONSENT_FLAG_SUFFIX, "")
p = InStrRev(s, "_")
If p > 0 Then s = Mid$(s, p + 1)
' The page (" 2", or " p2" before v4.8), then " 2" (second address / phone /
' email).
For pass = 1 To 2
p = InStrRev(s, " ")
If p = 0 Then Exit For
tail = Mid$(s, p + 1)
If pass = 1 And LCase$(Left$(tail, 1)) = "p" Then tail = Mid$(tail, 2)
If Len(tail) = 0 Or Not IsNumeric(tail) Then Exit For
s = Left$(s, p - 1)
Next pass
SearchKindOf = s
End Function

'==================================================================
' CheckSearchPdfsForPrivacyPage  -  optional, from Alt+F8.
'
' The searches check every PDF themselves; this shows what that check
' finds in an OSDD Searches folder already on disk: which PDFs carry
' Google's privacy page's title or links ("Before you continue to
' Google"), which look like its check pages - "Verifying your request" or
' "I'm not a robot", no results page in them (v4.9) - and which are small,
' with a count for each kind of search. A check page under a normal name
' passed as a result before v4.9. Each file listed shows its links to
' results and to Google's search tabs, so a page listed wrongly can be
' told apart; a PDF not from Edge's own PDF writer has no links to read
' and is listed as printed another way. Only counts go to the log, no file
' names. Read-only: nothing is renamed, moved or deleted.
'==================================================================
Public Sub CheckSearchPdfsForPrivacyPage()
Dim desk As String, ecm As String, startAt As String, folder As String
Dim pdfNames As New Collection, fn As String, k As Long, j As Long
Dim b() As Byte, mk As String, kind As String, sizeKb As Long, pageCount As Long, links As String
Dim kindName() As String, kindAll() As Long, kindHit() As Long, kindCount As Long, idx As Long
Dim hits As Long, hitLines As String, report As String
Dim resultLinks As Long, tabLinks As Long, verdict As String, flagged As Boolean, readOK As Boolean
Dim kindCheck() As Long, checkHits As Long, checkClean As Long, smallHits As Long, listed As Long
Dim otherHits As Long

On Error GoTo Fail
desk = Environ$("USERPROFILE") & "\OneDrive - Community Federal Savings Bank\Desktop"
If Len(Dir(desk, vbDirectory)) = 0 Then desk = Environ$("USERPROFILE") & "\Desktop"
startAt = desk & "\"
On Error Resume Next
ecm = SanitizeFileNamePart(Trim$(CStr(ThisWorkbook.Sheets("Sheet1").Range("J9").Value)))
If Len(ecm) > 0 Then
If Len(Dir(desk & "\" & ecm & "\OSDD Searches", vbDirectory)) > 0 Then
startAt = desk & "\" & ecm & "\OSDD Searches\"
End If
End If
On Error GoTo Fail

With Application.FileDialog(4)   ' 4 = msoFileDialogFolderPicker
.Title = "Pick the OSDD Searches folder to check"
.InitialFileName = startAt
If .Show <> -1 Then Exit Sub
folder = .SelectedItems(1)
End With
If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)

fn = Dir(folder & "\*.pdf")
Do While Len(fn) > 0
pdfNames.Add fn
fn = Dir()
Loop
If pdfNames.count = 0 Then
MsgBox "There are no PDFs in:" & vbCrLf & folder, vbInformation, "Search PDF Check"
Exit Sub
End If

ReDim kindName(1 To pdfNames.count)
ReDim kindAll(1 To pdfNames.count)
ReDim kindHit(1 To pdfNames.count)
ReDim kindCheck(1 To pdfNames.count)
For k = 1 To pdfNames.count
fn = CStr(pdfNames(k))
kind = SearchKindOf(fn)
idx = 0
For j = 1 To kindCount
If kindName(j) = kind Then
idx = j
Exit For
End If
Next j
If idx = 0 Then
kindCount = kindCount + 1
idx = kindCount
kindName(idx) = kind
End If
kindAll(idx) = kindAll(idx) + 1

mk = ""
pageCount = 0
resultLinks = 0
tabLinks = 0
readOK = ReadFileBytes(folder & "\" & fn, b)
If readOK Then
links = ConsentMarkersIn(b)
If TitleIsPrivacyPage(PdfTitleOf(b)) Then mk = "title"
If links <> "" Then mk = mk & IIf(mk = "", "", " + ") & "links: " & links
pageCount = PdfPageCount(b)
PdfLinkCounts b, resultLinks, tabLinks
End If
sizeKb = (FileLen(folder & "\" & fn) + 1023) \ 1024
flagged = (InStr(1, fn, CAPTCHA_FLAG_SUFFIX, vbTextCompare) > 0 Or _
InStr(1, fn, CONSENT_FLAG_SUFFIX, vbTextCompare) > 0)
If Not readOK Then
verdict = "couldn't be read"
ElseIf mk <> "" Then
verdict = "PRIVACY PAGE (" & mk & ")"
hits = hits + 1
kindHit(idx) = kindHit(idx) + 1
ElseIf Not PdfFromEdgeWriter(b) Then
verdict = "printed another way, not Edge's Save as PDF - links can't be read"
otherHits = otherHits + 1
ElseIf resultLinks = 0 And tabLinks = 0 Then
verdict = "CHECK PAGE - no results page in it"
checkHits = checkHits + 1
kindCheck(idx) = kindCheck(idx) + 1
If Not flagged Then checkClean = checkClean + 1
ElseIf FileLen(folder & "\" & fn) < CAPTCHA_SIZE_HINT Then
verdict = "small - Google found little?"
smallHits = smallHits + 1
Else
verdict = "results"
End If
If flagged Then verdict = verdict & ", already flagged"
' Listed: every page that isn't plainly results, and every one without a
' result link (a page Google found nothing for passes on its search tabs).
If verdict <> "results" Or resultLinks = 0 Then
listed = listed + 1
If listed <= 20 Then
hitLines = hitLines & vbCrLf & "  " & fn & "  (" & sizeKb & " KB, " & pageCount & _
" page(s); links: " & resultLinks & " to results, " & tabLinks & " search tabs) - " & verdict
End If
End If
Next k
If listed > 20 Then hitLines = hitLines & vbCrLf & "  ...and " & (listed - 20) & " more"

report = folder & vbCrLf & vbCrLf & pdfNames.count & " PDF(s) read:" & vbCrLf & _
"  " & checkHits & " look like Google's check pages ('Verifying your request' or 'I'm not a " & _
"robot' - no results page in them)" & IIf(checkClean > 0, ", " & checkClean & _
" of them under a normal name", "") & vbCrLf & _
"  " & hits & " Google's privacy page ('Before you continue to Google')" & vbCrLf & _
"  " & smallHits & " small results page(s) - Google found little" & vbCrLf & _
"  " & otherHits & " printed another way (Microsoft Print to PDF?) - judged by size only"
report = report & vbCrLf & vbCrLf & "Check pages / privacy pages / all, by kind of search:"
For j = 1 To kindCount
report = report & vbCrLf & "  " & kindName(j) & ": " & kindCheck(j) & " / " & kindHit(j) & _
" / " & kindAll(j)
Next j
If listed > 0 Then report = report & vbCrLf & vbCrLf & "Files:" & hitLines
If checkClean > 0 Then
report = report & vbCrLf & vbCrLf & "A check page under a normal name passed as a result " & _
"before v4.9. Run the case again and answer Yes to 'Re-run Failed Only?' to redo just " & _
"those, then run PDF Merge again."
End If
LogStep "SEARCH PDF CHECK: " & pdfNames.count & " PDF(s) - " & checkHits & " check page(s) (" & _
checkClean & " under a normal name), " & hits & " privacy page(s), " & smallHits & " small, " & _
otherHits & " printed another way"
TopMostMsgBox report, "Search PDF Check", MB_OK Or MB_ICONINFO
Exit Sub
Fail:
MsgBox "Couldn't check the folder." & vbCrLf & "Error " & Err.Number & ": " & Err.Description, _
vbExclamation, "Search PDF Check"
End Sub

' The Edge to launch - looked up once per run (v4.5), not per search.
Private Function GetEdgePath() As String
Dim candidates As Variant, p As Variant
If Len(m_edgePath) > 0 Then
GetEdgePath = m_edgePath
Exit Function
End If
candidates = Array( _
"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe", _
"C:\Program Files\Microsoft\Edge\Application\msedge.exe", _
Environ("LOCALAPPDATA") & "\Microsoft\Edge\Application\msedge.exe")

For Each p In candidates
If Dir(CStr(p)) <> "" Then
m_edgePath = CStr(p)
GetEdgePath = m_edgePath
Exit Function
End If
Next p
GetEdgePath = "msedge.exe"
End Function


'------------------------------------------------------------------
' INTERACTIVE MODE - fallback if USE_HEADLESS = False.
' User's Edge print dialog controls headers/footers.
'------------------------------------------------------------------
Private Function PrintSearchToPDF_Interactive(query As String, savePath As String, _
wsh As Object, ByVal PageNum As Long) As Boolean
On Error GoTo FuncFail

Dim baseURL As String, edgeArgs As String
Dim waitCounter As Long, retryPrint As Long, saveAttempts As Long
Dim isFileReady As Boolean, saveWindowReady As Boolean
Dim fileSizeCheck As Long
Dim retryResponse As VbMsgBoxResult
Dim askedCheck As Boolean, lastLen As Long, sameReads As Long, clearedCheck As Boolean, pageIsCheck As Boolean
Dim titleCheck As Long, titleHeld As Long
#If VBA7 Then
Dim hwndDialog As LongPtr, hEdge As LongPtr
#Else
Dim hwndDialog As Long, hEdge As Long
#End If

PrintSearchToPDF_Interactive = False
isFileReady = False

baseURL = SearchURL(query, PageNum)
StartSearch:
On Error Resume Next
If Dir(savePath) <> "" Then Kill savePath
' A new page for this search: a "keep it" for the old one goes (v4.4).
If Not m_smallAccepted Is Nothing Then m_smallAccepted.Remove LCase$(savePath)
On Error GoTo FuncFail
askedCheck = False
clearedCheck = False
titleCheck = 0

edgeArgs = BuildEdgeArgs(baseURL)
ShellExecute 0, "open", "msedge.exe", edgeArgs, "", 3

For waitCounter = 1 To 30
SmartWait t(0.5)
hEdge = FindEdgeBrowserWindow()
If hEdge <> 0 Then Exit For
If bAbort Then GoTo EmergencyClose
Next waitCounter
' Fallback: if the title-based match never fired (odd Edge build /
' locale), fall back to the first window of the class so we still try.
If hEdge = 0 Then hEdge = FindWindow("Chrome_WidgetWin_1", vbNullString)
' About 3 s for the page to show (v4.7). v4.11: then the Edge window's title
' is read (VisibleTitleCheck) - Google's "I'm not a robot" page or its
' privacy page stops the tool before Ctrl+P (AskBeforeSave), so the print
' box never covers it. Any other check ("Verifying your request") is
' printed, found in the saved page and asked about then, with the tab still
' open. Nothing waits on the analyst watching, or on the mouse.
If Not askedCheck And Not m_visibleCheckDeclined Then
SmartWait t(3)
If bAbort Then GoTo EmergencyClose
titleCheck = VisibleTitleCheck(hEdge, titleHeld)
If bAbort Then GoTo EmergencyClose
If titleCheck <> 0 Then GoTo AskBeforeSave
Else
SmartWait t(1.5)
End If

' Edge finding its window handle does NOT mean Edge has focus -
' Windows' foreground-lock can leave Excel as the active window
' (especially right after SafeCloseBrowserTab last handed focus
' back), in which case the keystrokes below would land on Excel
' instead of the browser. Force Edge to the foreground before we
' ever send it a keystroke.
If hEdge <> 0 Then ForceForeground hEdge
SmartWait t(0.3), True

retryPrint = 0
AttemptPrint:
If bAbort Then GoTo EmergencyClose

' Re-assert foreground AND verify before Ctrl+P - the old code just
' called ForceForeground and assumed it worked; if it didn't, Ctrl+P
' (and the save-dialog keys after) landed on Excel. Now we confirm
' Edge is actually the active window first, and if we can't, we
' retry/abort instead of firing keystrokes at Excel.
Dim pAttempt As Long, pFore As Boolean
pFore = False
For pAttempt = 1 To 6
If hEdge = 0 Then hEdge = FindEdgeBrowserWindow()
If hEdge <> 0 Then ForceForeground hEdge
SmartWait t(0.35), True
' Accept success when ANY Edge browser window is the foreground -
' robust to the handle differing from the exact one we grabbed.
If ForegroundIsEdge() Then pFore = True: Exit For
Next pAttempt

If Not pFore Then
retryPrint = retryPrint + 1
If retryPrint <= 2 Then
SmartWait t(1)
GoTo AttemptPrint
Else
GoTo TriggerRetryPrompt
End If
End If

wsh.SendKeys "^p"
SmartWait t(3)
If bAbort Then GoTo EmergencyClose
wsh.SendKeys "{ENTER}"

saveWindowReady = False
For waitCounter = 1 To 30
hwndDialog = FindWindow(vbNullString, "Save As")
If hwndDialog = 0 Then hwndDialog = FindWindow(vbNullString, "Save Print Output As")
If hwndDialog <> 0 Then saveWindowReady = True: Exit For
SmartWait t(0.4)
If bAbort Then GoTo EmergencyClose
Next waitCounter

If Not saveWindowReady Then
retryPrint = retryPrint + 1
If retryPrint <= 2 Then
SmartWait t(2)
GoTo AttemptPrint
Else
GoTo TriggerRetryPrompt
End If
End If
' v4.11: the log says how the page is saved. Only Edge's own "Save as PDF"
' (its "Save As" box) writes the links the check of the saved page reads
' (PdfIsCheckPage); Microsoft Print to PDF ("Save Print Output As") writes
' none, so its pages are judged by size alone - a big "Verifying your
' request" page would pass as results.
If FindWindow(vbNullString, "Save Print Output As") <> 0 Then
LogStep "  VISIBLE: saving via Microsoft Print to PDF - the saved page is judged by its size only"
Else
LogStep "  VISIBLE: saving via Edge's Save as PDF"
End If

SmartWait t(0.8)
CopyToClipboard savePath
SmartWait t(0.4)

saveAttempts = 0
Do While saveAttempts < 5
hwndDialog = FindWindow(vbNullString, "Save As")
If hwndDialog = 0 Then hwndDialog = FindWindow(vbNullString, "Save Print Output As")
If hwndDialog <> 0 Then ForceForeground hwndDialog

SmartWait t(1.2)

wsh.SendKeys "^a"
SmartWait t(0.3)
wsh.SendKeys "{DEL}"
SmartWait t(0.3)
wsh.SendKeys "+{INSERT}"
' Hard 1s floor (NOT scaled by TIMING_PROFILE) so the pasted
' filename has time to settle in the Save dialog field before we
' read it back.
SmartWait 1

' True verification: read the dialog's filename field back via
' Win32 (WM_GETTEXT on the file-name Edit control) and re-paste
' until it matches the path we intended. Catches the rare case
' where the paste didn't land - clipboard race, dialog not yet
' focused - before we commit the save with Alt+S.
Dim verifyTries As Long, fieldText As String, nameMatched As Boolean
nameMatched = False
For verifyTries = 1 To 4
fieldText = ReadSaveDialogFileName(hwndDialog)
If FileNameFieldMatches(fieldText, savePath) Then
nameMatched = True
Exit For
End If
If bAbort Then Exit For
' Mismatch (or couldn't read) - clear the field and paste again.
If hwndDialog <> 0 Then ForceForeground hwndDialog
wsh.SendKeys "^a"
SmartWait t(0.3)
wsh.SendKeys "{DEL}"
SmartWait t(0.3)
CopyToClipboard savePath
SmartWait t(0.3)
wsh.SendKeys "+{INSERT}"
SmartWait 1
Next verifyTries

If nameMatched Then
LogStep "  SAVE - filename field confirmed after " & verifyTries & " check(s)"
Else
LogStep "  SAVE warn - filename field never confirmed; proceeding anyway. field='" & _
fieldText & "'"
End If

wsh.SendKeys "%s"
SmartWait t(0.9)

hwndDialog = FindWindow(vbNullString, "Save As")
If hwndDialog = 0 Then hwndDialog = FindWindow(vbNullString, "Save Print Output As")
If hwndDialog = 0 Then Exit Do

If hwndDialog <> 0 Then ForceForeground hwndDialog
wsh.SendKeys "{ENTER}"
SmartWait t(0.9)

hwndDialog = FindWindow(vbNullString, "Save As")
If hwndDialog = 0 Then hwndDialog = FindWindow(vbNullString, "Save Print Output As")
If hwndDialog = 0 Then Exit Do

saveAttempts = saveAttempts + 1
Loop

For waitCounter = 1 To 40
SmartWait t(0.5)
If bAbort Then GoTo EmergencyClose

If Dir(savePath) <> "" Then
fileSizeCheck = 0
On Error Resume Next
fileSizeCheck = FileLen(savePath)
On Error GoTo FuncFail

If fileSizeCheck > MIN_PDF_SIZE_BYTES Then
isFileReady = True
Exit For
End If
End If
Next waitCounter

If isFileReady Then
' v4.3 - Google's "Verifying your request" page (or a CAPTCHA) prints far
' smaller than results. Google wants a person to click its Continue button,
' so the tab is kept open and the analyst asked to clear it; the page is
' then saved again from the same tab - no reload, as the page asks. Asked
' once per search, judged on the size once the file has stopped growing; a
' page still small after that is flagged by the sweep, as before.
lastLen = -1
sameReads = 0
For waitCounter = 1 To 12
On Error Resume Next
fileSizeCheck = FileLen(savePath)
On Error GoTo FuncFail
If fileSizeCheck = lastLen Then
sameReads = sameReads + 1
If sameReads >= 2 Then Exit For
Else
lastLen = fileSizeCheck
sameReads = 0
End If
SmartWait 0.4
If bAbort Then GoTo EmergencyClose
Next waitCounter
' Edge has finished writing it once it ends in "%%EOF"; a full-size page is
' then read for a results page too - Google's "Verifying your request" page
' can print over 100 KB (v4.9).
For waitCounter = 1 To 10
If PdfFileComplete(savePath) Then Exit For
SmartWait 0.5
If bAbort Then GoTo EmergencyClose
Next waitCounter
On Error Resume Next
fileSizeCheck = FileLen(savePath)
On Error GoTo FuncFail
pageIsCheck = False
If fileSizeCheck >= CAPTCHA_SIZE_HINT Then pageIsCheck = PdfIsCheckPage(savePath)
If (fileSizeCheck < CAPTCHA_SIZE_HINT Or pageIsCheck) And Not askedCheck And Not m_visibleCheckDeclined Then
askedCheck = True
LogStep "  VISIBLE: saved page is " & fileSizeCheck & "B" & IIf(pageIsCheck, ", no results page in it", _
", under " & CAPTCHA_SIZE_HINT & "B") & " - asking the analyst to clear Google's check in the open tab"
Application.StatusBar = "OSINT: click Continue on Google's page in Edge, then answer the box"
' The window just printed, so the box is over the page that is saved again.
If hEdge <> 0 Then ForceForeground hEdge
Select Case AskAnalystToClearCheck()
Case IDYES
On Error Resume Next
Kill savePath
On Error GoTo FuncFail
If Dir(savePath) = "" Then
LogStep "  VISIBLE: analyst cleared the check - saving the page again"
isFileReady = False
retryPrint = 0
clearedCheck = True
GoTo AttemptPrint
End If
LogStep "  VISIBLE: the small page couldn't be removed to save it again - left as it is"
Case IDNO
LogStep "  VISIBLE: analyst skipped this search - left flagged"
Case Else
m_visibleCheckDeclined = True
LogStep "  VISIBLE: analyst skipped this search - left flagged, no more asks this run"
End Select
ElseIf (fileSizeCheck < CAPTCHA_SIZE_HINT Or pageIsCheck) And clearedCheck Then
' Saved again after the analyst's Yes and still small, or still with no
' results page in it (v4.4, v4.9): Google found little or nothing for this
' search, or a check is still showing. The analyst says which; kept, it
' counts as this search's result this run.
If hEdge <> 0 Then ForceForeground hEdge
If ConfirmSmallResult() Then
KeepSmallResult savePath
LogStep "  VISIBLE: analyst kept the page (" & fileSizeCheck & "B" & IIf(pageIsCheck, _
", no results page in it", "") & ") as the result - Google found little"
Else
LogStep "  VISIBLE: analyst said a check is still showing - left flagged"
End If
End If
PrintSearchToPDF_Interactive = True
SmartWait t(0.5)
SafeCloseBrowserTab wsh
Exit Function
End If
TriggerRetryPrompt:
SafeCloseBrowserTab wsh
retryResponse = MsgBox("Failed to detect the saved PDF." & vbCrLf & vbCrLf & _
"VBA was looking for the file exactly here:" & vbCrLf & savePath & _
vbCrLf & vbCrLf & "Click Retry to restart this specific search.", _
vbRetryCancel + vbCritical + vbSystemModal, "Save/Naming Error")

If retryResponse = vbRetry Then
SmartWait t(0.5)
GoTo StartSearch
Else
PrintSearchToPDF_Interactive = False
Exit Function
End If
EmergencyClose:
SafeCloseBrowserTab wsh
SmartWait t(0.5)
Exit Function

AskBeforeSave:
' v4.11 - the Edge window's title shows Google's "I'm not a robot" page or its
' privacy page, before the page is printed (VisibleTitleCheck): the analyst
' is asked to clear it, with the box over that window. Nothing more is sent
' to Edge until they answer; asked once per search.
askedCheck = True
LogStep "  VISIBLE: Edge's title shows " & IIf(titleCheck = 2, "Google's privacy page", _
"an address, held " & titleHeld & "s (Google's robot page, or a slow load)") & _
" - asking the analyst to clear it before the save"
Application.StatusBar = "OSINT: clear Google's check in Edge, then answer the box"
If hEdge <> 0 Then ForceForeground hEdge
Select Case AskAnalystToClearCheck(True)
Case IDYES
LogStep "  VISIBLE: analyst cleared the check - saving the page"
retryPrint = 0
clearedCheck = True
GoTo AttemptPrint
Case IDNO
LogStep "  VISIBLE: analyst skipped this search before it was saved - nothing saved"
Case Else
m_visibleCheckDeclined = True
LogStep "  VISIBLE: analyst skipped this search before it was saved - nothing saved, " & _
"no more asks this run"
End Select
SafeCloseBrowserTab wsh
PrintSearchToPDF_Interactive = False
Exit Function

FuncFail:
On Error Resume Next
SafeCloseBrowserTab wsh
PrintSearchToPDF_Interactive = False
End Function

' Asks the analyst to clear Google's check in the Edge tab a Visible search
' just printed (v4.3) - or, with beforeSave (v4.7), is about to print: since
' v4.11, when the Edge window's title shows Google's "I'm not a robot" page
' or its privacy page (VisibleTitleCheck). The caller brings that Edge window to the
' front (any Edge window if none is), and the box is shown over it - not over
' Excel, as TopMostMsgBox does - so the page stays in view
' while they click. Returns IDYES (the results are showing: save the page),
' IDNO (skip this search) or IDCANCEL (skip, and stop asking this run).
Private Function AskAnalystToClearCheck(Optional ByVal beforeSave As Boolean = False) As Long
#If VBA7 Then
Dim hB As LongPtr
#Else
Dim hB As Long
#End If
Dim msg As String
On Error Resume Next
If Not ForegroundIsEdge() Then
hB = FindEdgeBrowserWindow()
If hB <> 0 Then ForceForeground hB
End If
SmartWait 0.5, True
On Error GoTo 0
If beforeSave Then
msg = "The tool stopped before saving this search: the Edge window's title shows " & _
"Google's 'I'm not a robot' page or its privacy page ('Before you continue to " & _
"Google'), not the results. Google wants a person to answer these, so the tool " & _
"doesn't." & vbCrLf & vbCrLf & _
"In the Edge window:" & vbCrLf & _
"  - 'I'm not a robot': tick it and complete the check." & vbCrLf & _
"  - 'Before you continue to Google': accept it." & vbCrLf & _
"  - 'Verifying your request': wait for the Continue button to turn blue, then " & _
"click it. Don't refresh the page." & vbCrLf & _
"  - Then let the results load." & vbCrLf & vbCrLf & _
"Yes - the results are showing (even if Google found nothing, or the page was only " & _
"slow to load): save the page." & vbCrLf & _
"No - skip this search (a page flagged earlier stays flagged)." & vbCrLf & _
"Cancel - skip it, and don't ask again this run." & vbCrLf & vbCrLf & _
"(Drag this box aside if it covers the page.)"
Else
msg = "The page saved for this search doesn't look like Google's results - it is " & _
"small, or it has no results or search tabs in it: Google is showing a check in place " & _
"of the results - its 'Verifying your request' page or its 'I'm not a robot' box - or " & _
"it found very little. Google wants a person to clear its checks, so the tool doesn't." & _
vbCrLf & vbCrLf & _
"You can use the mouse for this one step. In the Edge window:" & vbCrLf & _
"  - 'Verifying your request': wait for the Continue button to turn blue, then " & _
"click it. Don't refresh the page." & vbCrLf & _
"  - 'I'm not a robot': tick it and complete the check." & vbCrLf & _
"  - Then let the results load." & vbCrLf & vbCrLf & _
"Yes - the results are showing (even if Google found nothing): save the page " & _
"again." & vbCrLf & _
"No - skip this search (it stays flagged)." & vbCrLf & _
"Cancel - skip it, and don't ask again this run." & vbCrLf & vbCrLf & _
"(Drag this box aside if it covers the page.)"
End If
Beep
AskAnalystToClearCheck = MessageBoxW(0, StrPtr(msg), StrPtr("Clear Google's Check"), _
MB_YESNOCANCEL Or MB_ICONWARNING Or MB_TOPMOST Or MB_SETFOREGROUND Or MB_SYSTEMMODAL)
End Function

' Reads the Edge window of a Visible search by its title, before Ctrl+P
' (v4.11): 2 = Google's privacy page ("Before you continue..."), 3 = an
' address title ("https://www.google...") held SOLVE_CHECK_TITLE_SEC -
' Google's "I'm not a robot" page is titled with its address; a page still
' loading is too, for a moment - else 0: print as normal. A window whose
' title doesn't name Edge (the class fallback) reads 0. Google's
' "Verifying your request" page most likely reads 0 too; the check of the
' saved page catches it. The hold is in real time (GetTickCount), not t():
' a fast timing profile mustn't shorten it. heldSec: how long an address
' title was watched, for the log. ESC still stops the run.
#If VBA7 Then
Private Function VisibleTitleCheck(ByVal h As LongPtr, ByRef heldSec As Long) As Long
#Else
Private Function VisibleTitleCheck(ByVal h As Long, ByRef heldSec As Long) As Long
#End If
Dim ttl As String, s As Long, t0 As Long, ms As Double, guard As Long
On Error Resume Next
heldSec = 0
If h = 0 Then Exit Function
t0 = GetTickCount()
Do
ttl = WindowTitleText(h)
If InStr(1, ttl, "Edge", vbTextCompare) = 0 Then Exit Function
s = SolveTitleState(ttl)
If s = 2 Then
VisibleTitleCheck = 2
Exit Function
End If
If s <> 3 Then Exit Function
ms = CDbl(GetTickCount()) - CDbl(t0)
If ms < 0 Then ms = ms + 4294967296#
heldSec = CLng(Int(ms / 1000))
If ms >= SOLVE_CHECK_TITLE_SEC * 1000# Then
VisibleTitleCheck = 3
Exit Function
End If
guard = guard + 1
If guard > 100 Then Exit Function
SmartWait 0.25
If bAbort Then Exit Function
Loop
End Function

' Asked when the page saved again after the analyst's Yes is still small
' (v4.4), or still has no results page in it (v4.9): Google's results for a
' search that found little, or a check page still showing? True = keep it as
' the result. No is the default button, so a stray Enter doesn't keep a check
' page.
Private Function ConfirmSmallResult() As Boolean
Dim msg As String
msg = "The page saved again still doesn't look like Google's results - it is small, or " & _
"it has no results or search tabs in it." & _
vbCrLf & vbCrLf & _
"Is it Google's results for this search - 'did not match any documents', or only a " & _
"few results - and NOT 'Verifying your request' or 'I'm not a robot'?" & vbCrLf & vbCrLf & _
"Yes - it's the results: keep it as this search's result." & vbCrLf & _
"No - a check is still showing: leave it flagged."
Beep
ConfirmSmallResult = (MessageBoxW(0, StrPtr(msg), StrPtr("Keep This Page?"), _
MB_YESNO Or MB_DEFBUTTON2 Or MB_ICONQUESTION Or MB_TOPMOST Or MB_SETFOREGROUND Or _
MB_SYSTEMMODAL) = IDYES)
End Function

' The analyst's "keep it" for a small page, this run only (v4.4).
Private Sub KeepSmallResult(ByVal savePath As String)
On Error Resume Next
If m_smallAccepted Is Nothing Then Set m_smallAccepted = New Collection
m_smallAccepted.Remove LCase$(savePath)
m_smallAccepted.Add LCase$(savePath), LCase$(savePath)
End Sub

' True when the analyst kept this small page as the result this run (v4.4).
Private Function SmallResultAccepted(ByVal savePath As String) As Boolean
Dim v As Variant
On Error GoTo NotKept
If m_smallAccepted Is Nothing Then Exit Function
v = m_smallAccepted(LCase$(savePath))
SmallResultAccepted = True
NotKept:
End Function

' True when this search was flagged this run as a small page that isn't
' the robot page (v4.5): the rescue pass leaves it for the Visible re-run.
Private Function SmallPageFlagged(ByVal savePath As String) As Boolean
Dim v As Variant
On Error GoTo NotFlagged
If m_smallFlagged Is Nothing Then Exit Function
v = m_smallFlagged(LCase$(savePath))
SmallPageFlagged = True
NotFlagged:
End Function

' ---- Window / SendKeys helpers (interactive fallback only) ----
#If VBA7 Then
Private Sub ForceForeground(ByVal hTarget As LongPtr)
#Else
Private Sub ForceForeground(ByVal hTarget As Long)
#End If
On Error Resume Next
Dim tidMe As Long, tidTarget As Long, dummyPid As Long
tidMe = GetCurrentThreadId()
tidTarget = GetWindowThreadProcessId(hTarget, dummyPid)
AttachThreadInput tidTarget, tidMe, 1
BringWindowToTop hTarget
SetForegroundWindow hTarget
AttachThreadInput tidTarget, tidMe, 0
On Error GoTo 0
End Sub

' Reads a window's title bar text.
#If VBA7 Then
Private Function WindowTitleText(ByVal h As LongPtr) As String
#Else
Private Function WindowTitleText(ByVal h As Long) As String
#End If
On Error Resume Next
WindowTitleText = ""
If h = 0 Then Exit Function
Dim buf As String, n As Long
buf = String$(512, vbNullChar)
n = GetWindowText(h, buf, 512)
If n > 0 Then WindowTitleText = Left$(buf, n)
On Error GoTo 0
End Function

' Finds the REAL, visible Edge BROWSER window - not the first window of
' class "Chrome_WidgetWin_1" (which on Win10/11 is shared by every
' WebView2 surface: Widgets, Copilot, Outlook, Teams, the headless
' warm-up Edge...). Grabbing one of those ghost windows is why the
' foreground check never confirmed and the print keystrokes were never
' sent. We enumerate top-level windows of that class and return the
' first VISIBLE one whose title identifies it as Microsoft Edge.
#If VBA7 Then
Private Function FindEdgeBrowserWindow() As LongPtr
Dim h As LongPtr
#Else
Private Function FindEdgeBrowserWindow() As Long
Dim h As Long
#End If
On Error Resume Next
h = 0
Do
h = FindWindowEx(0, h, "Chrome_WidgetWin_1", vbNullString)
If h = 0 Then Exit Do
If IsWindowVisible(h) <> 0 Then
If InStr(1, WindowTitleText(h), "Microsoft", vbTextCompare) > 0 _
And InStr(1, WindowTitleText(h), "Edge", vbTextCompare) > 0 Then
FindEdgeBrowserWindow = h
Exit Function
End If
End If
Loop
On Error GoTo 0
End Function

' True if the CURRENT foreground window is an Edge browser window. Used
' instead of an exact-handle match so the keystrokes fire as long as an
' Edge browser (not Excel, not a dialog) genuinely holds focus.
Private Function ForegroundIsEdge() As Boolean
Dim ttl As String
ttl = WindowTitleText(GetForegroundWindow())
ForegroundIsEdge = (InStr(1, ttl, "Microsoft", vbTextCompare) > 0 _
And InStr(1, ttl, "Edge", vbTextCompare) > 0)
End Function

' ---- Save-dialog filename verification (interactive fallback) ----
' Reads the text currently sitting in the Save dialog's file-name
' Edit control so we can confirm our pasted path actually landed
' before pressing Alt+S. Returns "" if the control can't be found
' or has no text.
#If VBA7 Then
Private Function ReadSaveDialogFileName(ByVal hDlg As LongPtr) As String
Dim hEdit As LongPtr
#Else
Private Function ReadSaveDialogFileName(ByVal hDlg As Long) As String
Dim hEdit As Long
#End If
On Error Resume Next
ReadSaveDialogFileName = ""
If hDlg = 0 Then Exit Function

hEdit = FindFileNameEdit(hDlg)
If hEdit = 0 Then Exit Function

Dim n As Long
n = CLng(SendMessageLen(hEdit, WM_GETTEXTLENGTH, 0, 0))
If n <= 0 Then Exit Function

Dim buf As String
buf = String$(n + 1, vbNullChar)
SendMessageGetText hEdit, WM_GETTEXT, n + 1, buf

Dim z As Long
z = InStr(buf, vbNullChar)
If z > 0 Then buf = Left$(buf, z - 1)
ReadSaveDialogFileName = buf
On Error GoTo 0
End Function

' Locates the file-name Edit control inside the Save dialog. Tries
' the modern Win10/11 common-item-dialog hierarchy first, then the
' classic dialog layout, then a last-ditch direct Edit child.
#If VBA7 Then
Private Function FindFileNameEdit(ByVal hDlg As LongPtr) As LongPtr
Dim h As LongPtr, hEdit As LongPtr
#Else
Private Function FindFileNameEdit(ByVal hDlg As Long) As Long
Dim h As Long, hEdit As Long
#End If
On Error Resume Next

' Strategy 1 - modern: DUIViewWndClassName > DirectUIHWND >
' FloatNotifySink > ComboBox > Edit.
h = FindWindowEx(hDlg, 0, "DUIViewWndClassName", vbNullString)
If h <> 0 Then h = FindWindowEx(h, 0, "DirectUIHWND", vbNullString)
If h <> 0 Then h = FindWindowEx(h, 0, "FloatNotifySink", vbNullString)
If h <> 0 Then h = FindWindowEx(h, 0, "ComboBox", vbNullString)
If h <> 0 Then hEdit = FindWindowEx(h, 0, "Edit", vbNullString)
If hEdit <> 0 Then
FindFileNameEdit = hEdit
Exit Function
End If

' Strategy 2 - classic: ComboBoxEx32 > ComboBox > Edit.
h = FindWindowEx(hDlg, 0, "ComboBoxEx32", vbNullString)
If h <> 0 Then h = FindWindowEx(h, 0, "ComboBox", vbNullString)
If h <> 0 Then hEdit = FindWindowEx(h, 0, "Edit", vbNullString)
If hEdit <> 0 Then
FindFileNameEdit = hEdit
Exit Function
End If

' Strategy 3 - last ditch: first direct Edit child of the dialog.
FindFileNameEdit = FindWindowEx(hDlg, 0, "Edit", vbNullString)
On Error GoTo 0
End Function

' True if the dialog field text matches the path we intended to
' save to. Accepts a full-path match (the usual case, since we
' paste the whole path) and falls back to a base-filename match
' with or without the extension, since some dialogs show only the
' name.
Private Function FileNameFieldMatches(ByVal fieldText As String, _
ByVal fullPath As String) As Boolean
Dim a As String, b As String, baseName As String, baseNoExt As String
a = Trim$(fieldText)
b = Trim$(fullPath)
If Len(a) = 0 Then Exit Function

If StrComp(a, b, vbTextCompare) = 0 Then
FileNameFieldMatches = True
Exit Function
End If

a = Replace(a, """", "")
baseName = Mid$(b, InStrRev(b, "\") + 1)
If StrComp(a, baseName, vbTextCompare) = 0 Then
FileNameFieldMatches = True
Exit Function
End If

If InStrRev(baseName, ".") > 0 Then
baseNoExt = Left$(baseName, InStrRev(baseName, ".") - 1)
If StrComp(a, baseNoExt, vbTextCompare) = 0 Then FileNameFieldMatches = True
End If
End Function

Sub SafeCloseBrowserTab(wsh As Object)
Application.EnableCancelKey = xlDisabled
SmartWait t(1.2), True

#If VBA7 Then
Dim hwndBrowser As LongPtr
#Else
Dim hwndBrowser As Long
#End If

hwndBrowser = FindEdgeBrowserWindow()
If hwndBrowser = 0 Then hwndBrowser = FindWindow("Chrome_WidgetWin_1", vbNullString)

' CRITICAL SAFETY: never send Ctrl+W unless we've CONFIRMED Edge is
' the foreground window. If no Edge window is found, or we can't
' bring it to the foreground, we must NOT fire the keystroke - it
' would land on Excel, and Ctrl+W in Excel closes the workbook (the
' exact "the tool gets closed instead of the Edge tab" symptom).
If hwndBrowser = 0 Then
' Nothing to close, and firing keys now would hit Excel.
LogStep "  CLOSE-TAB skipped - no Edge window found (not sending Ctrl+W at Excel)"
Application.EnableCancelKey = xlInterrupt
Exit Sub
End If

' Try to bring Edge forward and VERIFY it actually is, retrying a few
' times. Only proceed to the close keystroke once it's confirmed.
Dim attempt As Long, isFore As Boolean
isFore = False
For attempt = 1 To 6
ForceForeground hwndBrowser
SmartWait t(0.35), True
If ForegroundIsEdge() Then
isFore = True
Exit For
End If
Next attempt

If Not isFore Then
' Could not confirm Edge is active - do NOT send Ctrl+W. Leaving a
' stray Edge tab open is harmless; closing the workbook is not.
LogStep "  CLOSE-TAB skipped - could not confirm Edge foreground after " & _
attempt & " tries (leaving tab open rather than risking Excel)"
Application.EnableCancelKey = xlInterrupt
Exit Sub
End If

' Edge confirmed foreground - safe to close the tab.
wsh.SendKeys "{ESC}"
SmartWait t(0.3), True
' Re-verify immediately before the destructive keystroke.
If ForegroundIsEdge() Then
wsh.SendKeys "^w"
SmartWait t(0.5), True
Else
LogStep "  CLOSE-TAB aborted - Edge lost foreground just before Ctrl+W"
End If

' Deliberately NOT calling AppActivate Application.caption here - doing
' so hands focus back to Excel and Windows' foreground-lock then keeps
' Excel active into the next iteration's keystrokes. Edge is
' re-foregrounded by the verify loop above instead.

Application.EnableCancelKey = xlInterrupt
End Sub

' Put text on the clipboard and verify it stuck. Some VDIs lose
' clipboard writes silently, so we read the value back; if that
' fails, we fall through to the htmlfile/IE trick as a backup.
Sub CopyToClipboard(ByVal text As String)
Dim objData As Object, verifyText As String
Dim clipboardSet As Boolean: clipboardSet = False

On Error Resume Next
Set objData = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
If Not objData Is Nothing Then
objData.SetText text
objData.PutInClipboard
objData.GetFromClipboard
verifyText = objData.GetText
If verifyText = text Then clipboardSet = True
End If
On Error GoTo 0

If Not clipboardSet Then
On Error Resume Next
Dim ieClip As Object
Set ieClip = CreateObject("htmlfile")
ieClip.ParentWindow.ClipboardData.SetData "text", text
Set ieClip = Nothing
On Error GoTo 0
End If

SmartWait t(0.3)
Set objData = Nothing
End Sub

' ---- Small string / data helpers ----
Function URLEncode(ByVal text As String) As String
Dim i As Long, Char As String, EncodedText As String
EncodedText = ""
For i = 1 To Len(text)
Char = Mid(text, i, 1)
Select Case Asc(Char)
Case 48 To 57, 65 To 90, 97 To 122
EncodedText = EncodedText & Char
Case 32
EncodedText = EncodedText & "+"
Case Else
' Zero-pad hex so single-digit byte values stay
' two characters wide (%0A, not %A). Some servers
' choke on the unpadded form.
EncodedText = EncodedText & "%" & Right("0" & Hex(Asc(Char)), 2)
End Select
Next i
URLEncode = EncodedText
End Function

Function SanitizeFileNamePart(ByVal text As String) As String
Dim invalidChars As Variant, i As Long

text = Replace(text, Chr(10), " ")
text = Replace(text, Chr(13), " ")
text = Replace(text, Chr(9), " ")

invalidChars = Array("""", "/", "\", ":", "*", "?", "<", ">", "|")
For i = LBound(invalidChars) To UBound(invalidChars)
text = Replace(text, invalidChars(i), " ")
Next i

Do While InStr(text, "  ") > 0
text = Replace(text, "  ", " ")
Loop

text = Trim(text)
If IsReservedFilename(text) Then text = "_" & text

SanitizeFileNamePart = text
End Function

Private Function NormalizeSpaces(ByVal text As String) As String
' Collapse runs of whitespace into a single space. Unlike
' SanitizeFileNamePart this doesn't strip any characters - it
' just normalises spacing so "John  Smith" becomes "John Smith".
' We use a bounded For loop instead of Do While so there is no
' chance of an infinite loop on weird input.
LogStep "  NormalizeSpaces entry, inLen=" & Len(text)
On Error Resume Next
text = Replace(text, Chr(9), " ")      ' tab
text = Replace(text, Chr(10), " ")     ' LF
text = Replace(text, Chr(11), " ")     ' VT
text = Replace(text, Chr(12), " ")     ' FF
text = Replace(text, Chr(13), " ")     ' CR
text = Replace(text, Chr(160), " ")    ' non-breaking space
Dim i As Long
For i = 1 To 50
If InStr(text, "  ") = 0 Then Exit For
text = Replace(text, "  ", " ")
Next i
NormalizeSpaces = Trim$(text)
LogStep "  NormalizeSpaces exit, outLen=" & Len(NormalizeSpaces) & " iter=" & (i - 1)
On Error GoTo 0
End Function

' Returns the name with a trailing legal/business suffix removed (e.g.
' "Acme Trading LLC" -> "Acme Trading"), or "" if the name doesn't end
' in one of the known suffixes. A leading comma before the suffix
' ("Acme Trading, Inc.") is dropped too. Only used to build the extra
' Negative News "without legal extension" search - every other search
' keeps the full name as entered.
Private Function StripLegalExtension(ByVal Name As String) As String
    On Error Resume Next
    Dim s As String
    s = Trim$(Name)
    If s = "" Then Exit Function

    ' Known suffixes. Comparison is case-insensitive and ignores a
    ' trailing period on the last token, so "Inc" and "Inc." both match.
    ' Multiword suffixes MUST come first so "Pvt Ltd" is matched whole
    ' before the single-word "Ltd" strips only half of it.
    Dim suffixes As Variant
    suffixes = Array("PRIVATE LIMITED", "PVT LTD", _
                     "LLC", "L.L.C.", "LLP", "LP", "PLLC", "PLC", _
                     "INC", "INCORPORATED", "CORP", "CORPORATION", _
                     "LTD", "LIMITED", "CO", "COMPANY", _
                     "GMBH", "AG", "SARL", "SA", "NV", "BV", "PTY", "PVT")

    ' Compare on a period-stripped, upper-cased copy of the trailing word(s).
    Dim words() As String
    words = Split(s, " ")
    Dim nWords As Long
    nWords = UBound(words) + 1
    If nWords < 2 Then Exit Function   ' a lone token isn't "name + suffix"

    Dim j As Long, suf As String, sufWords As Long, tail As String
    For j = LBound(suffixes) To UBound(suffixes)
        suf = CStr(suffixes(j))
        sufWords = UBound(Split(suf, " ")) + 1
        If nWords > sufWords Then          ' must leave at least one base word
            tail = JoinLastWords(words, sufWords)
            If NormalizeSuffixToken(tail) = NormalizeSuffixToken(suf) Then
                StripLegalExtension = JoinFirstWords(words, nWords - sufWords)
                ' Drop a trailing comma the suffix was hanging off of.
                Do While Len(StripLegalExtension) > 0 And _
                         Right$(StripLegalExtension, 1) = ","
                    StripLegalExtension = Left$(StripLegalExtension, Len(StripLegalExtension) - 1)
                Loop
                StripLegalExtension = Trim$(StripLegalExtension)
                Exit Function
            End If
        End If
    Next j
    On Error GoTo 0
End Function

' Upper-case a token and strip periods/commas so "L.L.C.," = "LLC".
Private Function NormalizeSuffixToken(ByVal t As String) As String
    t = UCase$(Trim$(t))
    t = Replace(t, ".", "")
    t = Replace(t, ",", "")
    NormalizeSuffixToken = Trim$(t)
End Function

Private Function JoinLastWords(ByRef words() As String, ByVal n As Long) As String
    Dim k As Long, out As String
    For k = UBound(words) - n + 1 To UBound(words)
        out = out & IIf(out = "", "", " ") & words(k)
    Next k
    JoinLastWords = out
End Function

Private Function JoinFirstWords(ByRef words() As String, ByVal n As Long) As String
    Dim k As Long, out As String
    For k = LBound(words) To LBound(words) + n - 1
        out = out & IIf(out = "", "", " ") & words(k)
    Next k
    JoinFirstWords = out
End Function

' Appends one OSDD run's summary to the LOCAL "Audit_Log" sheet - the
' v3.4 OSINT run log (Date&Time | Analyst ID | ECM | Total Entities |
' Total Searches | Time Taken | Tool Version | Error Diagnostic |
' CAPTCHA Flagged).
' Best-effort and fully self-contained: it creates the sheet (with the
' v3.4 headers) if missing, respects sheet/workbook protection, and
' swallows any error so it can never disrupt the search run.
Private Sub WriteLocalAuditLog(ByVal ecmCase As String, ByVal entityCount As Long, _
    ByVal searchCount As Long, ByVal timeString As String, _
    ByVal captchaFlagged As Long, ByVal errDiag As String)
    On Error Resume Next
    Dim ws As Worksheet, wasProt As Boolean, wbWasProt As Boolean, r As Long

    Set ws = ThisWorkbook.Sheets("Audit_Log")
    If ws Is Nothing Then
        ' Recreate the tab with its v3.4 header row if it's ever missing.
        wbWasProt = ThisWorkbook.ProtectStructure
        If wbWasProt Then ThisWorkbook.Unprotect Password:="p7ss"
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        ws.Name = "Audit_Log"
        ws.Range("A1:I1").Value = Array("Date & Time", "Analyst ID", "ECM Case ID", _
            "Total Entities", "Total Searches", "Time Taken", "Tool Version", _
            "Error Diagnostic", "CAPTCHA Flagged")
        If wbWasProt Then ThisWorkbook.Protect Password:="p7ss", Structure:=True
    End If
    If ws Is Nothing Then Exit Sub

    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect Password:="p7ss"

    r = ws.Cells(ws.Rows.count, "A").End(xlUp).row + 1
    If r < 2 Then r = 2
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 2).Value = Environ$("USERNAME")
    ws.Cells(r, 3).Value = ecmCase
    ws.Cells(r, 4).Value = entityCount
    ws.Cells(r, 5).Value = searchCount
    ws.Cells(r, 6).Value = timeString
    ws.Cells(r, 7).Value = TOOL_VERSION
    ws.Cells(r, 8).Value = errDiag
    ws.Cells(r, 9).Value = captchaFlagged

    If wasProt Then ws.Protect Password:="p7ss"
    On Error GoTo 0
End Sub

Private Function IsReservedFilename(ByVal Name As String) As Boolean
Dim reserved As Variant, r As Variant, upper As String
reserved = Array("CON", "PRN", "AUX", "NUL", _
"COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
"LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9")
upper = UCase(Name)
For Each r In reserved
If upper = r Then IsReservedFilename = True: Exit Function
Next r
End Function

Private Function SheetExists(wb As Workbook, sheetName As String) As Boolean
Dim s As Worksheet
On Error Resume Next
Set s = wb.Sheets(sheetName)
SheetExists = Not s Is Nothing
On Error GoTo 0
End Function

' TIMING_PROFILE scales every internal wait by a single factor so
' we can dial things tighter on a fast machine or looser on a
' struggling VDI without touching individual sleep calls.
Private Function t(BaseSeconds As Single) As Single
Select Case TIMING_PROFILE
Case "FAST": t = BaseSeconds * 0.7
Case "SLOW": t = BaseSeconds * 1.5
Case Else:   t = BaseSeconds
End Select
End Function

' DoEvents-friendly sleep. Keeps Excel responsive, listens for the
' ESC key so the analyst can cancel, and survives a midnight
' rollover (Timer resets to 0 after 86 400 seconds).
' v4.5: rests WAIT_SLICE_MS between looks (Windows' Sleep). It used to loop
' flat out, which kept one CPU core at 100% for the whole run - half of a
' 2-vCPU VDI, taken from the two Edge workers. Excel, ESC and the Visible-
' mode timings are unchanged: it still looks every 10-20 ms.
Sub SmartWait(Seconds As Single, Optional IgnoreESC As Boolean = False)
Const WAIT_SLICE_MS As Long = 10
Dim EndTime As Single
EndTime = Timer + Seconds
Do While Timer < EndTime
DoEvents
If Not IgnoreESC Then
If GetAsyncKeyState(27) <> 0 Then
bAbort = True
Exit Sub
End If
End If
If Timer < EndTime - 86000 Then EndTime = EndTime - 86400
Sleep WAIT_SLICE_MS
Loop

' Drain any ESC presses we swallowed while ignoring them.
If IgnoreESC Then GetAsyncKeyState 27
End Sub

' ==========================================================
' OSDD SEARCHES PER ENTITY - Operating Manual 4.7 (External Research)
' ==========================================================
' Every search below saves SEARCH_PAGES page(s) of results (one), and
' Negative News two:
'   - Name, as recorded;
'   - Address, for the address on Sheet1 and each additional address;
'   - Name + Address, for each of those addresses;
'   - Telephone, for each number given;
'   - Email, for each address given (searched as an exact phrase);
'   - Negative News: the procedure string with the Negative News name - the
'     name typed in W, or else the name as recorded without its legal
'     extension (LLC, Inc...), every other word kept.
' Files: <prefix><n>_<kind>.pdf, named as the naming checklist has them
' (v4.8): Name, Address, Name+Address, Additional Address <m> and
' Name+Additional Address <m> (m = 2, 3, 4 - the second address on),
' Telephone, Email, and Negative News 1 and Negative News 2 - a search that
' saves more than one page numbers each "<kind> <page>". Files saved under the
' old names (Google, Google+Address, Address <m>, Negative News p2...) are
' renamed to these when the case is run again (RenameOldSearchFiles).
' ==========================================================
Private Sub QueueEntitySearches(ByVal tasks As Collection, ByVal folder As String, _
    ByVal prefix As String, ByVal label As String, ByVal fullName As String, _
    ByVal negName As String, ByVal negWords As String, ByVal mainAddr As String, _
    ByVal extraAddrs As Collection, ByVal phones As Collection, ByVal emails As Collection)

    Dim n As Long, addrs As Collection, item As Variant, k As Long, tag As String

    If fullName = "" Then Exit Sub
    n = 1

    QueueSearch tasks, fullName, folder, prefix, n, "Name", "Name", label, SEARCH_PAGES

    Set addrs = New Collection
    If mainAddr <> "" Then addrs.Add mainAddr
    If Not extraAddrs Is Nothing Then
        For Each item In extraAddrs
            If Not InList(addrs, SanitizeFileNamePart(CStr(item))) Then addrs.Add SanitizeFileNamePart(CStr(item))
        Next item
    End If
    k = 0
    For Each item In addrs
        k = k + 1
        tag = IIf(k = 1, "", " " & k)
        QueueSearch tasks, CStr(item), folder, prefix, n, IIf(k = 1, "Address", "Additional Address" & tag), _
            "Address" & tag, label, SEARCH_PAGES
        QueueSearch tasks, fullName & " + " & CStr(item), folder, prefix, n, _
            IIf(k = 1, "Name+Address", "Name+Additional Address" & tag), "Name + Address" & tag, label, SEARCH_PAGES
    Next item

    If Not phones Is Nothing Then
        k = 0
        For Each item In phones
            k = k + 1
            tag = IIf(phones.count = 1, "", " " & k)
            QueueSearch tasks, CStr(item), folder, prefix, n, "Telephone" & tag, "Telephone" & tag, label, SEARCH_PAGES
        Next item
    End If

    If Not emails Is Nothing Then
        k = 0
        For Each item In emails
            k = k + 1
            tag = IIf(emails.count = 1, "", " " & k)
            QueueSearch tasks, """" & CStr(item) & """", folder, prefix, n, "Email" & tag, "Email" & tag, label, SEARCH_PAGES
        Next item
    End If

    If negName <> "" Then
        QueueSearch tasks, """" & negName & """" & negWords, folder, prefix, n, "Negative News", _
            "Negative News", label, 2
    End If
End Sub

' One search, queued once per page: Array(query, savePath, page,
' description, entity label) - the task shape RunSearchBatch expects.
' A search of more than one page numbers its files "<kind> 1", "<kind> 2"
' (v4.8; page 1 had no number and page 2 was "<kind> p2").
Private Sub QueueSearch(ByVal tasks As Collection, ByVal query As String, ByVal folder As String, _
    ByVal prefix As String, ByRef n As Long, ByVal kind As String, ByVal desc As String, _
    ByVal label As String, ByVal pages As Long)
    Dim p As Long
    For p = 1 To pages
        tasks.Add Array(query, folder & "\" & prefix & n & "_" & kind & IIf(pages > 1, " " & p, "") & ".pdf", _
            p, desc & " page " & p, label)
        n = n + 1
    Next p
End Sub

' Searches an earlier version saved under the old names - Google,
' Google+Address, Address <m>, Google+Address <m>, Negative News and Negative
' News p2 - take this version's names (v4.8), keeping their number, so a
' re-run finds them and the folder doesn't hold both names for the PDF merge.
' Only where the new name isn't there yet; flagged copies too. Counts are
' logged, never names.
Private Sub RenameOldSearchFiles(ByVal tasks As Collection)
    Dim i As Long, a As Variant, newPath As String, oldPath As String, suf As Variant, moved As Long
    On Error Resume Next
    For i = 1 To tasks.count
        a = tasks(i)
        newPath = CStr(a(1))
        oldPath = OldSearchPath(newPath)
        If oldPath <> "" Then
            For Each suf In Array("", CAPTCHA_FLAG_SUFFIX, CONSENT_FLAG_SUFFIX)
                If Dir(FlagPathWithSuffix(oldPath, CStr(suf))) <> "" Then
                    If Dir(FlagPathWithSuffix(newPath, CStr(suf))) = "" Then
                        Err.Clear
                        Name FlagPathWithSuffix(oldPath, CStr(suf)) As FlagPathWithSuffix(newPath, CStr(suf))
                        If Err.Number = 0 Then moved = moved + 1
                    End If
                End If
            Next suf
        End If
    Next i
    Err.Clear
    If moved > 0 Then LogStep "NAMES: " & moved & " file(s) saved under the old search names renamed " & _
        "to the naming checklist's (v4.8)"
End Sub

' The name an earlier version gave a search file (v4.8): "..._1_Name.pdf" ->
' "..._1_Google.pdf", "..._5_Name+Additional Address 2.pdf" ->
' "..._5_Google+Address 2.pdf", "..._9_Negative News 2.pdf" ->
' "..._9_Negative News p2.pdf"; "" for a name that didn't change.
Private Function OldSearchPath(ByVal newPath As String) As String
    Dim p As Long, kind As String, oldKind As String
    If LCase$(Right$(newPath, 4)) <> ".pdf" Then Exit Function
    p = InStrRev(newPath, "_")
    If p = 0 Then Exit Function
    kind = Mid$(newPath, p + 1, Len(newPath) - p - 4)
    If kind = "Name" Then
        oldKind = "Google"
    ElseIf kind = "Name+Address" Then
        oldKind = "Google+Address"
    ElseIf Left$(kind, 19) = "Additional Address " Then
        oldKind = "Address " & Mid$(kind, 20)
    ElseIf Left$(kind, 24) = "Name+Additional Address " Then
        oldKind = "Google+Address " & Mid$(kind, 25)
    ElseIf kind = "Negative News 1" Then
        oldKind = "Negative News"
    ElseIf Left$(kind, 14) = "Negative News " Then
        oldKind = "Negative News p" & Mid$(kind, 15)
    End If
    If oldKind <> "" Then OldSearchPath = Left$(newPath, p) & oldKind & ".pdf"
End Function

' Telephone numbers / email addresses from one box: entries separated by
' semicolons; one with an "@" is an email, the rest are phones.
Private Sub ParseContacts(ByVal s As String, ByRef phones As Collection, ByRef emails As Collection)
    Dim item As Variant
    Set phones = New Collection
    Set emails = New Collection
    For Each item In SplitList(s)
        If InStr(CStr(item), "@") > 0 Then emails.Add CStr(item) Else phones.Add CStr(item)
    Next item
End Sub

' Semicolon (or line) separated text as a list: trimmed, blanks dropped,
' repeats (any case) dropped.
Private Function SplitList(ByVal s As String) As Collection
    Dim out As New Collection, parts() As String, i As Long, t As String
    s = Replace(Replace(Replace(s, vbCrLf, ";"), vbLf, ";"), vbCr, ";")
    parts = Split(s, ";")
    For i = LBound(parts) To UBound(parts)
        t = Trim$(Replace(parts(i), Chr(160), " "))
        Do While InStr(t, "  ") > 0
            t = Replace(t, "  ", " ")
        Loop
        If t <> "" Then
            If Not InList(out, t) Then out.Add t
        End If
    Next i
    Set SplitList = out
End Function

Private Function InList(ByVal c As Collection, ByVal s As String) As Boolean
    Dim item As Variant
    For Each item In c
        If StrComp(CStr(item), s, vbTextCompare) = 0 Then
            InList = True
            Exit Function
        End If
    Next item
End Function

' The Negative News name when none is typed: the name as it is, without an
' entity's legal extension (LLC, Inc, Ltd...). Every other word stays -
' middle names, initials and suffixes too - so the exact phrase searched is
' the name as recorded.
Private Function NegNewsName(ByVal fullName As String) As String
    Dim s As String
    s = Trim$(Replace(fullName, Chr(160), " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NegNewsName = StripLegalExtension(s)
    If NegNewsName = "" Then NegNewsName = s
End Function

' The Negative News name OSDD Search searches for a name as typed on Sheet1:
' cleaned the way the search cleans names, then NegNewsName. Sheet1 shows it
' in the Negative News cell beside the name (OsddFillNegNews).
Public Function OsddNegNewsName(ByVal rawName As String) As String
    Dim s As String
    s = SanitizeFileNamePart(Trim$(rawName))
    If s <> "" Then OsddNegNewsName = NegNewsName(s)
End Function

' A cell value as text; "" for an error value (#N/A etc.).
Private Function CellStr(ByVal x As Variant) As String
    If Not IsError(x) Then CellStr = CStr(x)
End Function

' Letters and digits only, upper case - for comparing names and addresses.
Private Function AddrKey(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    s = UCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z0-9]" Then out = out & ch
    Next i
    AddrKey = out
End Function

' Every queued search with its search terms and full URL, as a CSV beside
' the PDFs (UTF-8, opens in Excel): the Operating Manual asks for the
' search terms and full URL of each search to be documented. Best effort -
' a log that can't be written (e.g. open in Excel) never stops the run.
Private Sub WriteSearchLog(ByVal tasks As Collection, ByVal path As String)
    Dim stm As Object, i As Long, t As Variant
    On Error GoTo Done
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText "File,Entity,Search,Page,Search terms,URL" & vbCrLf
    For i = 1 To tasks.count
        t = tasks(i)
        stm.WriteText CsvField(Mid$(CStr(t(1)), InStrRev(CStr(t(1)), "\") + 1)) & "," & _
            CsvField(CStr(t(4))) & "," & CsvField(CStr(t(3))) & "," & CStr(t(2)) & "," & _
            CsvField(CStr(t(0))) & "," & CsvField(SearchURL(CStr(t(0)), CLng(t(2)))) & vbCrLf
    Next i
    stm.SaveToFile path, 2      ' overwrite
    stm.Close
Done:
End Sub

Private Function CsvField(ByVal s As String) As String
    CsvField = """" & Replace(s, """", """""") & """"
End Function

' The Google URL a search is printed from (num=100, hl=en, page 2 from
' result 11). Every search builds it here - the headless workers, Visible
' mode and the search log - so the log shows the URL actually printed.
Private Function SearchURL(ByVal query As String, ByVal pageNum As Long) As String
    SearchURL = "https://www.google.com/search?q=" & URLEncode(query) & "&num=100&hl=en"
    If pageNum > 1 Then SearchURL = SearchURL & "&start=" & ((pageNum - 1) * 10)
    ' See CONSENT_SKIP_PARAM_ENABLED (v4.2).
    If CONSENT_SKIP_PARAM_ENABLED Then SearchURL = SearchURL & "&ucbcb=1"
End Function

'==================================================================
' OSDD INPUTS ON SHEET1
'
' Beside the customer and counterparty rows, in columns V:AB (laid out by
' modInstallUpdate):
'   V      Listed Entity - a tick box; ticked, no Negative News search
'   W      Negative News name. Filled in by itself when a name is typed or
'          pasted (OsddFillNegNews) - the name as recorded, without its
'          legal extension (LLC, Inc...) - and can be changed. Blank =
'          that same name.
'   X:Z    up to 3 other addresses
'   AA     phone(s), AB email(s) - several separated by ;
'   Customer:        banner row 12 ("Customer OSDD Inputs", beside
'                    Customer Information), headers row 13, inputs row 14
'   Counterparties:  banner row 16 ("Counterparty OSDD Inputs"),
'                    headers row 17, inputs rows 18-22, each beside its
'                    counterparty
' The Alert Related Information rows (5-10) and banner, and the Country
' Risk Rating banner and rows (Excel Risk Class, T26:AB27) run across to
' AB. Row 23 (the old
' Counterparty 6) is hidden. Themes are chosen with Ctrl+Shift+T (the
' theme manager's ChooseTheme), not on the sheet.
'==================================================================

' Gives the inputs the look of the counterparty table in whatever theme is
' active - headers like row 17, each input row like T on its row - and
' carries the look of
' the Alert Related Information rows and the country risk rows on from T
' to AB (the themes paint those rows only as far as T). The banners are
' shapes, so the theme styles those itself. The theme manager calls this
' after every theme change.
Public Sub StyleOsddInputs()
    Dim ws As Worksheet, wasProt As Boolean, evts As Boolean, r As Variant
    Dim heads As Range, inputs As Range

    Set ws = ThisWorkbook.Sheets("Sheet1")
    If Left$(CellStr(ws.Range("W13").Value), 13) <> "Negative News" Then Exit Sub   ' not set up
    evts = Application.EnableEvents
    Application.EnableEvents = False
    wasProt = ws.ProtectContents
    On Error Resume Next
    If wasProt Then ws.Unprotect Password:="p7ss"

    For Each r In Array(5, 6, 7, 8, 9, 10, 26, 27)
        CopyLook ws.Range("T" & r), ws.Range("U" & r & ":AB" & r)
    Next r

    Set heads = ws.Range("V13:AB13,V17:AB17")
    Set inputs = ws.Range("V14:AB14,V18:AB22")

    ' One row at a time: on a range of several areas Excel will not draw the
    ' borders between rows, and the counterparty inputs lost their row lines.
    For Each r In Array(13, 17)
        CopyLook ws.Range("T17"), ws.Range("V" & r & ":AB" & r)
    Next r
    With heads
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = False
        .ShrinkToFit = False
    End With

    For Each r In Array(14, 18, 19, 20, 21, 22)
        CopyLook ws.Range("T" & r), ws.Range("V" & r & ":AB" & r)
    Next r
    ' Row 23 is hidden, and the line under Counterparty 5 is drawn from the
    ' bottom of row 23 (as the table's own is): give V23:AB23 the same.
    CopyLook ws.Range("T23"), ws.Range("V23:AB23")
    inputs.HorizontalAlignment = xlCenter
    inputs.VerticalAlignment = xlCenter
    ' Phones as text, so a typed number keeps its digits.
    ws.Range("AA14,AA18:AA22").NumberFormat = "@"
    inputs.Locked = False
    ' The tick boxes' cells hold TRUE / FALSE; the box shows it.
    ws.Range("V14,V18:V22").NumberFormat = ";;;"

    ws.Range("J23").MergeArea.Locked = True
    ws.Range("T23").Locked = True

    If wasProt Then ws.Protect Password:="p7ss"
    Application.EnableEvents = evts
End Sub

' Search Matrix (laid out by modInstallUpdate) has a 13-row block per
' entity - the customer, then counterparties 1-5 - and rows 4-11 of each
' block are the panel's extra searches (other addresses, phone, email).
' Recalculates it and rebuilds the links, all rows showing. Sheet1's
' Worksheet_Change runs it when the panel or a name changes, and Search
' Matrix's Worksheet_Activate whenever the sheet is opened.
Public Sub RefreshOsddMatrix()
    Dim sm As Worksheet, wasProt As Boolean, evts As Boolean

    On Error Resume Next
    Set sm = ThisWorkbook.Sheets("Search Matrix")
    If sm Is Nothing Then Exit Sub
    If CStr(sm.Range("B5").Value) <> "Other Address 1" Then Exit Sub    ' not laid out
    evts = Application.EnableEvents
    Application.EnableEvents = False
    wasProt = sm.ProtectContents
    If wasProt Then sm.Unprotect Password:="p7ss"
    sm.Calculate
    sm.Rows("2:79").Hidden = False
    If wasProt Then sm.Protect Password:="p7ss"
    Application.EnableEvents = evts
    Application.Run "RefreshSearchMatrixHyperlinks"
End Sub

' Zooms Sheet1 so all of it - A2:AB28, the rows below are hidden - fits
' the Excel window without scrolling. Excel works the percentage out for
' the screen it is on, so it is run on opening the workbook
' (ThisWorkbook's Workbook_Open) and by modSheet1Setup.
Public Sub FitSheet1ToWindow()
    Dim ws As Worksheet, keep As String, wasProt As Boolean
    EcmWatchStart                     ' the ECM import watcher, as the workbook opens
    On Error GoTo Done
    Set ws = ThisWorkbook.Sheets("Sheet1")
    ThisWorkbook.Activate
    ws.Activate
    keep = ActiveCell.Address
    On Error Resume Next
    ws.Range("A2:AB28").Select
    If Err.Number <> 0 Then
        ' The protection doesn't allow selecting locked cells.
        Err.Clear
        wasProt = True
        ws.Unprotect Password:="p7ss"
        ws.Range("A2:AB28").Select
    End If
    ActiveWindow.Zoom = True
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range(keep).Select
    If wasProt Then ws.Protect Password:="p7ss"
Done:
End Sub

Private Sub CopyLook(ByVal src As Range, ByVal dst As Range)
    On Error Resume Next
    If src.Interior.Pattern = xlNone Then
        dst.Interior.Pattern = xlNone
    Else
        dst.Interior.Pattern = xlSolid
        dst.Interior.Color = src.Interior.Color
    End If
    With dst.Font
        .Name = src.Font.Name
        .Size = src.Font.Size
        .Color = src.Font.Color
        .Bold = src.Font.Bold
        .Italic = src.Font.Italic
        .Underline = src.Font.Underline
    End With
    CopyEdge src.Borders(xlEdgeTop), dst, xlEdgeTop
    CopyEdge src.Borders(xlEdgeBottom), dst, xlEdgeBottom
    CopyEdge src.Borders(xlEdgeLeft), dst, xlEdgeLeft
    CopyEdge src.Borders(xlEdgeRight), dst, xlEdgeRight
    CopyEdge src.Borders(xlEdgeBottom), dst, xlInsideHorizontal
    CopyEdge src.Borders(xlEdgeRight), dst, xlInsideVertical
End Sub

Private Sub CopyEdge(ByVal b As Border, ByVal dst As Range, ByVal edge As Long)
    On Error Resume Next
    If b.LineStyle = xlNone Then
        dst.Borders(edge).LineStyle = xlNone
    Else
        dst.Borders(edge).LineStyle = b.LineStyle
        dst.Borders(edge).Weight = b.Weight
        dst.Borders(edge).Color = b.Color
    End If
End Sub

' One entity's OSDD inputs from its row: 14 for the customer, 18-22 for
' counterparties 1-5. A ticked Listed Entity box (V) leaves negName empty,
' so no Negative News search is queued.
Private Sub ReadOsddInputs(ByVal ws As Worksheet, ByVal r As Long, ByVal fullName As String, _
    ByVal mainAddr As String, ByRef negName As String, ByRef addrs As Collection, _
    ByRef phones As Collection, ByRef emails As Collection)
    Dim typed As String, item As Variant

    If ws.Range("V" & r).Value = True Then
        negName = ""
    Else
        negName = NormalizeSpaces(CellStr(ws.Range("W" & r).Value))
        If negName = "" Then negName = NegNewsName(fullName)
    End If

    typed = CellStr(ws.Range("X" & r).Value) & ";" & CellStr(ws.Range("Y" & r).Value) & ";" & _
        CellStr(ws.Range("Z" & r).Value)
    Set addrs = New Collection
    For Each item In SplitList(typed)
        If AddrKey(CStr(item)) <> AddrKey(mainAddr) Then addrs.Add CStr(item)
    Next item

    ParseContacts CellStr(ws.Range("AA" & r).Value) & ";" & CellStr(ws.Range("AB" & r).Value), phones, emails
End Sub

'==================================================================
' SHEET1: THE NEGATIVE NEWS NAME, AND PASTING
'==================================================================

' A name typed or pasted in J13 (the customer) or J18-J22 (counterparties
' 1-5) puts the name OSDD Search will search in the Negative News cell
' beside it - W14 for the customer, W18-W22 for each counterparty - where
' it can be changed. Clearing the name clears it; changing the name fills
' it in afresh. Sheet1's Worksheet_Change calls this once it has
' capitalised the name, so the cell shows the name as the search reads it.
' onlyBlank: fill only empty Negative News cells (the installer, for names
' already on the sheet).
Public Sub OsddFillNegNews(ByVal changed As Range, Optional ByVal onlyBlank As Boolean = False)
    Dim ws As Worksheet, cell As Range, r As Long, evts As Boolean, wasProt As Boolean, done As String
    EcmWatchStart                     ' (re)starts the ECM import watcher if Excel lost it

    Set ws = ThisWorkbook.Sheets("Sheet1")
    If Not changed.Worksheet Is ws Then Exit Sub
    evts = Application.EnableEvents
    Application.EnableEvents = False
    wasProt = ws.ProtectContents
    On Error Resume Next
    If wasProt Then ws.Unprotect Password:="p7ss"
    For Each cell In changed.Cells
        r = cell.Row
        If cell.Column = 10 And (r = 13 Or (r >= CP_FIRST_ROW And r <= CP_LAST_ROW)) Then
            If InStr(done, "|" & r & "|") = 0 Then
                done = done & "|" & r & "|"
                With ws.Range("W" & IIf(r = 13, OSDD_CUST_ROW, r))
                    If Not onlyBlank Or Trim$(CellStr(.Value)) = "" Then
                        .Value = OsddNegNewsName(CellStr(ws.Range("J" & r).Value))
                    End If
                End With
            End If
        End If
    Next cell
    If wasProt Then ws.Protect Password:="p7ss"
    Application.EnableEvents = evts
End Sub

' Ctrl+V on Sheet1 (ThisWorkbook sets the key while this workbook is the
' active one). Excel's own paste brings the source's fonts and colours (and,
' onto a dropdown cell, removes its list), stops at merged cells, and
' spreads text with line breaks over the cells below, where locked ones make
' it fail. This puts what was copied into the selected input cell as plain
' text instead, in the sheet's own look:
'   - text copied anywhere (ECM, a web page, an email): all of it in that one
'     cell, lines joined with ", " - with "; " in Phone and Email, the way
'     several are entered there;
'   - several cells copied in Excel, one under another: one each into the
'     input cells below, as Excel would (a cell with line breaks in it stays
'     one cell);
'   - several input cells selected: the same text into each;
'   - a dropdown cell takes only one of its choices;
'   - a case the ECM floater copied (ecm-to-tool.js "Copy to tool"): Ctrl+V
'     anywhere in the tool fills Sheet1 with it (FillCaseFromPayload).
' What was copied stays on the clipboard, so it can go into more cells
' (Sheet1's protection otherwise ends a copy made in Excel after the first
' paste). Anywhere else - another sheet, a locked cell, a tick box, a
' picture on the clipboard, cut cells - it is Excel's own paste.
Public Sub OsddPaste()
    Dim ws As Worksheet, start As Range, cell As Range, target As Range
    Dim txt As String, why As String, vals As Collection, i As Long, seen As String

    EcmWatchStart                     ' (re)starts the ECM import watcher if Excel lost it
    On Error GoTo NativePaste
    Set ws = ThisWorkbook.Sheets("Sheet1")
    If Not ActiveWorkbook Is ThisWorkbook Then GoTo NativePaste
    txt = ClipboardText()
    If IsCasePayload(txt) Then
        On Error GoTo Failed
        FillCaseFromPayload txt
        Exit Sub
    End If
    If Not ActiveSheet Is ws Then GoTo NativePaste
    If TypeName(Selection) <> "Range" Then GoTo NativePaste
    If Application.CutCopyMode = xlCut Then GoTo NativePaste
    Set start = PasteTarget(ActiveCell)
    If start Is Nothing Then GoTo NativePaste
    If Len(txt) = 0 Then GoTo NativePaste
    ' Cells copied in Excel come one per row; anything else is one value.
    If Application.CutCopyMode = xlCopy Then
        Set vals = ExcelCopyRows(txt)
    Else
        Set vals = New Collection
        vals.Add txt
    End If
    If vals.Count = 0 Then Exit Sub
    If vals.Count = 1 And Len(CellText(CStr(vals(1)), start)) = 0 Then Exit Sub

    On Error GoTo Failed
    If vals.Count > 1 Then
        ' A column of cells copied in Excel: one each, down from the selected cell.
        Set cell = start
        For i = 1 To vals.Count
            If cell Is Nothing Then Exit For
            PutPasted cell, CellText(CStr(vals(i)), cell)
            Set cell = NextInputBelow(cell)
        Next i
    ElseIf Selection.Cells.CountLarge > 1 And Selection.Cells.CountLarge <= 500 Then
        ' The same text into every selected input cell (a merged block once).
        For Each cell In Selection.Cells
            Set target = PasteTarget(cell)
            If Not target Is Nothing Then
                If InStr(seen, "|" & target.Address & "|") = 0 Then
                    seen = seen & "|" & target.Address & "|"
                    PutPasted target, CellText(CStr(vals(1)), target)
                End If
            End If
        Next cell
    Else
        PutPasted start, CellText(CStr(vals(1)), start)
    End If
    ' Writing to the sheet ends a copy made in Excel; put the text back so
    ' Ctrl+V goes on working.
    If IsClipboardFormatAvailable(13) = 0 Then PutClipboardText txt
    Exit Sub

Failed:
    why = Err.Description
    On Error GoTo -1
    On Error Resume Next
    MsgBox "That couldn't be pasted: " & why, vbExclamation, "Paste"
    Exit Sub

NativePaste:
    On Error GoTo -1
    On Error Resume Next
    Application.CommandBars.ExecuteMso "Paste"
    If Err.Number <> 0 Then
        Err.Clear
        ActiveSheet.Paste
    End If
End Sub

' Whether txt is a case the ECM floater (ecm-to-tool.js) copied: "AMLTOOL1",
' the separator ChrW(166), then key=value pairs split by it - all on one line.
Private Function IsCasePayload(ByVal txt As String) As Boolean
    IsCasePayload = (Left$(txt, 9) = "AMLTOOL1" & ChrW(166))
End Function

' Fills Sheet1 from a case the ECM floater copied: ECM Case (J9), Alert ID
' (J10), Customer Name (J13), Customer Address (J14), the country's ISO Code 2
' (L27 - Sheet1 fills the country, ISO Code 3 and the risk from it), Program
' Name (J7: the Program_Library entry that matches ECM's program), the
' customer's phone (AA14), email (AB14) and other addresses (X14:Z14), and
' counterparties 1-5 - name (J18-J22), then address (T18-T22) and other
' addresses (X:Z of its row). A case from the floater's "Full case" carries
' its transaction file (trx=): EcmFullCase then makes the case folder, puts
' the file in it, runs Export Trx File and fills from the transactions.
' Each is written as if typed, events on, so Sheet1 capitalises names and
' addresses and fills the Negative News cells. A blank field is left as it is.
' Another case already on Sheet1 is cleared first, as Reset clears it, once
' the user says so; the same case again is just filled in again.
Private Sub FillCaseFromPayload(ByVal txt As String)
    Dim ws As Worksheet, parts() As String, i As Long, p As Long, k As String, v As String
    Dim ecm As String, alertId As String, nm As String, addr As String, ctry As String
    Dim pDesc As String, pName As String, iso2 As String, prog As String, word As String
    Dim cur As String, done As String, notes As String, phone As String, email As String
    Dim oa(1 To 3) As String, cpName(1 To 5) As String, cpAddr(1 To 5) As String, n As Long, nOa As Long, nCp As Long
    Dim cpOa(1 To 5, 1 To 3) As String, m As Long, trxName As String, trxAt As String, hasTrx As Boolean

    Set ws = ThisWorkbook.Sheets("Sheet1")
    parts = Split(Replace(Replace(txt, vbCr, " "), vbLf, " "), ChrW(166))
    For i = 1 To UBound(parts)
        p = InStr(parts(i), "=")
        If p > 1 Then
            k = LCase$(Trim$(Left$(parts(i), p - 1)))
            v = Trim$(Mid$(parts(i), p + 1))
            Select Case k
                Case "ecm": ecm = v
                Case "alert": alertId = v
                Case "name": nm = v
                Case "address": addr = v
                Case "country": ctry = v
                Case "progdesc": pDesc = v
                Case "progname": pName = v
                Case "phone": phone = v
                Case "email": email = v
                Case "oaddr1", "oaddr2", "oaddr3": oa(CLng(Right$(k, 1))) = v
                Case "trx": trxName = v: hasTrx = True
                Case "trxat": trxAt = v
                Case Else
                    If k Like "c[1-5]name" Then cpName(CLng(Mid$(k, 2, 1))) = v
                    If k Like "c[1-5]addr" Then cpAddr(CLng(Mid$(k, 2, 1))) = v
                    If k Like "c[1-5]oa[1-3]" Then cpOa(CLng(Mid$(k, 2, 1)), CLng(Right$(k, 1))) = v
            End Select
        End If
    Next i
    If ecm = "" Then
        TopMostMsgBox "The case from ECM has no ECM Case - press Read case in the ECM panel, then import it again.", _
            "Fill from ECM", MB_ICONWARNING
        Exit Sub
    End If

    ' A case the watcher already took in (the floater sends it as a file and on
    ' the clipboard) is not imported again by a Ctrl+V without asking.
    If hasTrx And Not mEcmAutoImporting Then
        If EcmPayloadId(txt) <> "" And EcmPayloadId(txt) = mEcmLastAuto Then
            If TopMostMsgBox("Case " & ecm & " was imported from the ECM panel already. Import it again?", _
                "Fill from ECM", MB_YESNO Or MB_ICONQUESTION) <> IDYES Then Exit Sub
        End If
        mEcmLastAuto = EcmPayloadId(txt)
        EcmClipboardTaken mEcmLastAuto
    End If

    Application.EnableEvents = True
    ws.Activate
    cur = Trim$(CellStr(ws.Range("J9").Value))
    If cur <> "" And cur <> ecm Then
        If TopMostMsgBox("Sheet1 has ECM case " & cur & ". Fill it with case " & ecm & " instead?" & vbCrLf & vbCrLf & _
            "Everything Reset clears is cleared first - the decision, counterparties, OSDD inputs and country.", _
            "Fill from ECM", MB_YESNO Or MB_ICONQUESTION) <> IDYES Then Exit Sub
        ClearCaseInputs ws
    End If

    PutCaseValue ws, "J9", ecm
    done = "ECM Case"
    If alertId <> "" Then
        PutCaseValue ws, "J10", alertId
        done = done & ", Alert ID"
    End If
    If nm <> "" Then
        PutCaseValue ws, "J13", nm
        done = done & ", Customer Name"
    End If
    If addr <> "" Then
        PutCaseValue ws, "J14", addr
        done = done & ", Customer Address"
    End If
    If ctry <> "" Then
        iso2 = CountryIso2(ws, ctry)
        If iso2 <> "" Then
            PutCaseValue ws, "L27", iso2
            done = done & ", Country (" & iso2 & ")"
        Else
            notes = notes & vbCrLf & "Country: """ & ctry & """ isn't in Sheet1's country list - pick it yourself."
        End If
    End If
    If pDesc <> "" Or pName <> "" Then
        prog = MatchProgram(pDesc, word)
        If prog = "" Then prog = MatchProgram(pName, word)
        If prog <> "" Then
            PutCaseValue ws, "J7", prog
            done = done & ", Program Name"
            If word <> "" Then
                notes = notes & vbCrLf & "Program Name: """ & Trim$(prog) & """ was matched only on the word """ & _
                    word & """ - please check."
            End If
        Else
            notes = notes & vbCrLf & "Program: """ & IIf(pDesc <> "", pDesc, pName) & _
                """ isn't in Program_Library - pick Program Name yourself."
        End If
    End If
    If phone <> "" Then
        PutCaseValue ws, "AA14", phone
        done = done & ", Phone"
    End If
    If email <> "" Then
        PutCaseValue ws, "AB14", email
        done = done & ", Email"
    End If
    For n = 1 To 3
        If oa(n) <> "" Then
            PutCaseValue ws, Choose(n, "X14", "Y14", "Z14"), oa(n)
            nOa = nOa + 1
        End If
    Next n
    If nOa > 0 Then done = done & ", Other address" & IIf(nOa > 1, "es (" & nOa & ")", "")
    ' Each counterparty's name before its address, so Sheet1 fills its
    ' Negative News cell from the name.
    For n = 1 To 5
        If cpName(n) <> "" Then
            PutCaseValue ws, "J" & (17 + n), cpName(n)
            nCp = nCp + 1
        End If
        If cpAddr(n) <> "" Then PutCaseValue ws, "T" & (17 + n), cpAddr(n)
        For m = 1 To 3
            If cpOa(n, m) <> "" Then PutCaseValue ws, Choose(m, "X", "Y", "Z") & (17 + n), cpOa(n, m)
        Next m
    Next n
    If nCp > 0 Then done = done & ", Counterparties (" & nCp & ")"
    If hasTrx Then
        EcmFullCase ws, ecm, alertId, trxName, trxAt, done & "." & notes
        Exit Sub
    End If
    MsgBox "Sheet1 filled from ECM case " & ecm & ":" & vbCrLf & "   " & done & "." & notes & vbCrLf & vbCrLf & _
        "Check the fields before going on.", vbInformation, "Fill from ECM"
End Sub

' What Reset (ClearForm) clears, cleared the way it clears it - events off -
' before another case goes on Sheet1.
Private Sub ClearCaseInputs(ByVal ws As Worksheet)
    Dim evts As Boolean
    evts = Application.EnableEvents
    Application.EnableEvents = False
    On Error Resume Next
    ws.Unprotect Password:="p7ss"
    ws.Range("J5:J11, J13:J15, J18:J23, T18:T23, G27, L27:S27, T27:U27, V14:AB14, V18:AB22").Value = ""
    ws.Protect Password:="p7ss"
    Application.EnableEvents = evts
    Application.Run "RefreshSearchMatrixHyperlinks"
    On Error GoTo 0
End Sub

' One value into Sheet1 as if typed: unprotected first (Program Name can be
' locked), events on so Sheet1's own handling runs; a value starting = + - @
' is kept as text (a text-format cell, like Phone, keeps it as it is).
Private Sub PutCaseValue(ByVal ws As Worksheet, ByVal addr As String, ByVal v As String)
    On Error Resume Next
    ThisWorkbook.Unprotect Password:="p7ss"
    ws.Unprotect Password:="p7ss"
    On Error GoTo 0
    If ws.Range(addr).NumberFormat <> "@" And v Like "[=+@-]*" Then v = "'" & v
    ws.Range(addr).Value = v
End Sub

'==================================================================
' ECM IMPORT WATCHER
'
' The floater's "Import to tool" saves the case to Downloads as
' <ECM>_AMLTOOL.txt, after the transaction file, and puts it on the clipboard
' too (marked auto=1). While the tool is open it looks every 5 seconds: a case
' file in Downloads is taken (renamed first, so a second open copy of the tool
' can't take it too), read and deleted; failing that, a case on the clipboard
' sent in the last 30 minutes is read. Either way the case is imported once -
' the tool comes to the front, FillCaseFromPayload, then EcmFullCase - with no
' Ctrl+V. Started when the workbook opens (Workbook_Open's FitSheet1ToWindow,
' Auto_Open) and by Ctrl+V, stopped when it closes (Auto_Close); Alt+F8 >
' EcmWatchStart / EcmWatchStop by hand.
'==================================================================
Public Sub Auto_Open()
    EcmWatchStart
End Sub

Public Sub Auto_Close()
    EcmWatchStop
End Sub

Public Sub EcmWatchStart()
    On Error Resume Next
    If mEcmNextTick > Now Then Exit Sub               ' already watching
    mEcmNextTick = Now + TimeSerial(0, 0, 5)
    Application.OnTime mEcmNextTick, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!EcmWatchTick"
End Sub

Public Sub EcmWatchStop()
    On Error Resume Next
    If mEcmNextTick <> 0 Then
        Application.OnTime mEcmNextTick, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!EcmWatchTick", , False
    End If
    mEcmNextTick = 0
End Sub

Public Sub EcmWatchTick()
    Dim f As String
    On Error GoTo Done
    ' A second chain of checks (left by a reset) ends here.
    If mEcmNextTick <> 0 And Now < mEcmNextTick - TimeSerial(0, 0, 1) Then Exit Sub
    mEcmNextTick = 0
    If Not mEcmBusy Then
        f = EcmTakeCaseFile()
        If f <> "" Then
            mEcmBusy = True
            EcmImportCaseFile f
        Else
            f = EcmClipboardCase()
            If f <> "" Then
                mEcmBusy = True
                EcmImportPayload f
            End If
        End If
    End If
Done:
    mEcmBusy = False
    EcmWatchStart
End Sub

' A case the floater's Import to tool put on the clipboard - marked auto=1,
' sent in the last 30 minutes, not imported yet - looked at only when the
' clipboard has changed and the copy isn't Excel's own. "" when there is none.
Private Function EcmClipboardCase() As String
    Dim seq As Long, txt As String, id As String, sent As Date
    On Error Resume Next
    seq = GetClipboardSequenceNumber()
    If seq = mEcmClipSeq Then Exit Function
    mEcmClipSeq = seq
    If Application.CutCopyMode <> False Then Exit Function
    If IsClipboardFormatAvailable(13) = 0 Then Exit Function
    txt = Trim$(Replace(Replace(ClipboardText(), vbCr, ""), vbLf, ""))
    If Not IsCasePayload(txt) Then Exit Function
    If InStr(1, txt, ChrW(166) & "auto=1", vbBinaryCompare) = 0 Then Exit Function
    id = EcmPayloadId(txt)
    If id = "" Or id = mEcmLastAuto Then Exit Function
    sent = EcmStamp(Mid$(id, InStr(id, "|") + 1))
    If sent < Now - TimeSerial(0, 30, 0) Then Exit Function
    EcmClipboardCase = txt
End Function

' "ECM|sent at" of a case from the floater (its ecm= and trxat=), or "".
Private Function EcmPayloadId(ByVal txt As String) As String
    Dim parts() As String, i As Long, ecm As String, sentAt As String
    parts = Split(txt, ChrW(166))
    For i = 1 To UBound(parts)
        If LCase$(Left$(parts(i), 4)) = "ecm=" Then ecm = Trim$(Mid$(parts(i), 5))
        If LCase$(Left$(parts(i), 6)) = "trxat=" Then sentAt = Trim$(Mid$(parts(i), 7))
    Next i
    If ecm <> "" And sentAt <> "" Then EcmPayloadId = ecm & "|" & sentAt
End Function

' Imports a case from the floater with the tool in front - once: the same case
' sent at the same time (from its file and the clipboard) is imported once.
Private Sub EcmImportPayload(ByVal txt As String)
    Dim id As String, ecm As String
    id = EcmPayloadId(txt)
    If id <> "" And id = mEcmLastAuto Then Exit Sub
    mEcmLastAuto = id
    EcmClipboardTaken id
    On Error Resume Next
    ForceForeground Application.hwnd
    AppActivate Application.caption
    On Error GoTo 0
    ThisWorkbook.Activate
    ' The same case already on Sheet1 (worked on since?) is not filled again unasked.
    If id <> "" Then ecm = Left$(id, InStr(id, "|") - 1)
    If ecm <> "" And Trim$(CellStr(ThisWorkbook.Sheets("Sheet1").Range("J9").Value)) = ecm Then
        If TopMostMsgBox("Case " & ecm & " is on Sheet1 already. Import it again from the ECM panel - fill Sheet1 " & _
            "again and export again?", "Import from ECM", MB_YESNO Or MB_ICONQUESTION) <> IDYES Then Exit Sub
    End If
    mEcmAutoImporting = True
    FillCaseFromPayload txt
    mEcmAutoImporting = False
End Sub

' A case taken in stays on the clipboard for Ctrl+V, but without its auto=1
' mark, so the watcher never takes it in again (not even after Excel restarts).
Private Sub EcmClipboardTaken(ByVal id As String)
    Dim cur As String
    On Error Resume Next
    If id = "" Then Exit Sub
    If Application.CutCopyMode <> False Then Exit Sub
    cur = ClipboardText()
    If InStr(1, cur, ChrW(166) & "auto=1", vbBinaryCompare) = 0 Then Exit Sub
    If EcmPayloadId(Trim$(Replace(Replace(cur, vbCr, ""), vbLf, ""))) <> id Then Exit Sub
    PutClipboardText Replace(cur, ChrW(166) & "auto=1", "")
    mEcmClipSeq = GetClipboardSequenceNumber()
End Sub

' Alt+F8: whether the ECM import watcher is running (it is started if not), the
' Downloads folder it looks in, and the floater's case files there.
Public Sub EcmWatchStatus()
    Dim dl As Variant, f As String, files As String, pat As Variant, msg As String, wasOn As Boolean, dirs As String
    wasOn = (mEcmNextTick > Now - TimeSerial(0, 0, 1))
    EcmWatchStart
    For Each dl In EcmDownloadFolders()
        dirs = dirs & vbCrLf & "   " & dl
        For Each pat In Array("*_AMLTOOL*.txt", "*_AMLTOOL*.taken", "*_AMLTOOL*.failed")
            f = Dir$(dl & "\" & pat)
            Do While f <> ""
                files = files & vbCrLf & "   " & f & "  (" & Format$(FileDateTime(dl & "\" & f), "dd mmm hh:nn:ss") & ")"
                f = Dir$()
            Loop
        Next pat
    Next dl
    If wasOn Then
        msg = "The ECM import watcher is running: next look at " & Format$(mEcmNextTick, "hh:nn:ss") & "."
    Else
        msg = "The ECM import watcher was NOT running - it is started now. (It starts by itself when the tool " & _
            "opens; if it keeps stopping, tell whoever looks after the tool.)"
    End If
    msg = msg & vbCrLf & vbCrLf & "It looks in:" & dirs & vbCrLf & "and at the clipboard." & vbCrLf & vbCrLf & _
        "Case files from the ECM panel there:" & IIf(files = "", vbCrLf & "   none", files) & vbCrLf & vbCrLf & _
        "Last case taken in: " & IIf(mEcmLastAuto = "", "none since the tool opened", Replace(mEcmLastAuto, "|", " (sent ") & _
        IIf(mEcmLastAuto = "", "", ")")) & vbCrLf & vbCrLf & _
        "A case file waiting there for more than a few seconds while the watcher runs: the case is older than " & _
        "30 minutes, or the browser saves downloads to another folder. No case file at all: the browser held " & _
        "back the second download (let the site download multiple files) - the clipboard still carries it."
    TopMostMsgBox msg, "ECM import watcher", MB_ICONINFO
End Sub

' The oldest <ECM>_AMLTOOL.txt in Downloads saved in the last 30 minutes (an
' older one is left alone - it is not imported hours later), taken: renamed
' to .taken. Returns the taken file's path, or "".
Private Function EcmTakeCaseFile() As String
    Dim dl As Variant, f As String, best As String, bestDir As String, bestT As Date, t As Date, taken As String
    On Error Resume Next
    For Each dl In EcmDownloadFolders()
        f = Dir$(dl & "\*_AMLTOOL*.txt")
        Do While f <> ""
            t = FileDateTime(dl & "\" & f)
            If t >= Now - TimeSerial(0, 30, 0) Then
                If best = "" Or t < bestT Then best = f: bestDir = dl: bestT = t
            End If
            f = Dir$()
        Loop
    Next dl
    If best = "" Then Exit Function
    taken = bestDir & "\" & Left$(best, Len(best) - 4) & ".taken"
    If Dir$(taken) <> "" Then Kill taken
    Err.Clear
    Name bestDir & "\" & best As taken
    If Err.Number = 0 Then EcmTakeCaseFile = taken
End Function

' Reads a taken case file and imports the case, with the tool in front; the
' file is deleted once the import has run. If the import stops with an error
' it says so, and the file is kept as .failed in Downloads.
Private Sub EcmImportCaseFile(ByVal path As String)
    Dim txt As String, errNo As Long, errText As String
    On Error GoTo Failed
    txt = Trim$(Replace(Replace(EcmReadUtf8(path), vbCr, ""), vbLf, ""))
    If Not IsCasePayload(txt) Then Err.Raise 5, , "the file is not a case from the ECM panel"
    EcmImportPayload txt
    On Error Resume Next
    Kill path
    Exit Sub

Failed:
    errNo = Err.Number
    errText = Err.Description
    mEcmAutoImporting = False
    Resume Report                     ' out of the error, so the lines below run whatever happens
Report:
    On Error Resume Next
    Name path As Left$(path, Len(path) - Len(".taken")) & ".failed"
    TopMostMsgBox "The case from the ECM panel (" & Mid$(path, InStrRev(path, "\") + 1) & ") could not be imported:" & _
        vbCrLf & "error " & errNo & " - " & errText & vbCrLf & vbCrLf & _
        "Its file is kept in Downloads as .failed. Press Import to tool in the panel again, or use Copy to tool and Ctrl+V.", _
        "Import from ECM", MB_ICONWARNING
End Sub

Private Function EcmReadUtf8(ByVal path As String) As String
    Dim st As Object
    On Error GoTo Failed
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    EcmReadUtf8 = st.ReadText
    st.Close
    If Left$(EcmReadUtf8, 1) = ChrW$(65279) Then EcmReadUtf8 = Mid$(EcmReadUtf8, 2)
    Exit Function
Failed:
    EcmReadUtf8 = ""
End Function

'==================================================================
' FULL CASE FROM ECM
'
' The floater's "Full case" reads the case, saves its transaction file to
' Downloads (Export Transactions on the Statistics page, as
' <ECM>_<Velocity Alert ID>_<file name>) and copies the case with
' "trx=<that name>" and "trxat=<yyyymmddhhnnss>". Its Ctrl+V fills Sheet1
' (FillCaseFromPayload) and then EcmFullCase:
'   1. makes the case folder where Export Trx File looks for it -
'      <Desktop>\<ECM>\Transaction Files and \Pivot (START's folders);
'   2. takes the file from Downloads - waiting while it finishes
'      downloading, asking for it when it isn't there - unzips a .zip and
'      copies the Excel file(s) into Transaction Files. A Transaction Files
'      folder that already has an Excel file is used as it is;
'   3. runs Export Trx File as EN Network - no picker, no "complete" message
'      (Module9's EcmSetAutoExport, run by name, so an older Module9 just
'      shows its picker);
'   4. fills Sheet1 from the exported transactions (EcmFillFromTransactions)
'      and says what was done.
' Nothing is deleted from Downloads; only blank Sheet1 cells are filled.
'==================================================================
Private Sub EcmFullCase(ByVal ws As Worksheet, ByVal ecm As String, ByVal alertId As String, _
    ByVal trxName As String, ByVal trxAt As String, ByVal filled As String)
    Dim FSO As Object, caseDir As String, trxDir As String, src As String, have As String
    Dim why As String, steps As String, sig As String, t0 As Date, fillNote As String, made As String

    On Error GoTo Failed
    Set FSO = CreateObject("Scripting.FileSystemObject")
    caseDir = EcmCaseFolder(FSO, ecm)
    trxDir = caseDir & "\Transaction Files"
    steps = "Case folder: " & caseDir

    have = EcmExcelFiles(trxDir)
    If have <> "" Then
        steps = steps & vbCrLf & "Transaction Files already had " & have & " - used as it is, nothing copied."
    Else
        src = EcmFindDownload(ecm, trxName, trxAt)
        If src = "" Then
            EcmDone ws, ecm, filled, steps & vbCrLf & "No transaction file, so no export. Put it in " & _
                trxDir & " and press Export Trx File."
            Exit Sub
        End If
        why = EcmPutTrxFile(FSO, src, trxDir, ecm)
        have = EcmExcelFiles(trxDir)
        If why = "" And have = "" Then why = "No Excel file came out of " & FSO.GetFileName(src) & "."
        If why <> "" Then
            EcmDone ws, ecm, filled, steps & vbCrLf & why & vbCrLf & "No export was run."
            Exit Sub
        End If
        steps = steps & vbCrLf & "Transaction Files: " & have
        If LCase$(FSO.GetExtensionName(src)) = "zip" Then steps = steps & " (unzipped from " & FSO.GetFileName(src) & ")"
    End If

    ' Export Trx File as EN Network, as if its button were pressed on Sheet1.
    sig = EcmCdSignature()
    t0 = Now
    Application.StatusBar = "ECM case " & ecm & ": exporting the transactions (EN Network) ..."
    ThisWorkbook.Activate
    ws.Activate
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!EcmSetAutoExport", "EN", True
    If Err.Number <> 0 Then steps = steps & vbCrLf & "(Module9 is older than Module2 - its export picker shows; " & _
        "import the new Module9 for the EN export without it.)"
    Err.Clear
    On Error GoTo Failed
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Consolidated_AML_Workflow"
    EcmAutoExportOff
    Application.StatusBar = False
    made = EcmNewExport(FSO, caseDir, t0)
    If made = "" Then
        steps = steps & vbCrLf & "The EN Network export did not finish (it stopped with a message) - " & _
            "press Export Trx File when ready; the counterparties then need filling in yourself."
    Else
        steps = steps & vbCrLf & "Exported (EN Network): " & made
        If EcmCdSignature() <> sig Or EcmCdHasAlert(alertId) Then
            fillNote = EcmFillFromTransactions(ws, EcmNonAlertedRows(caseDir))
        Else
            fillNote = "Counterparties and addresses not filled - this export did not refresh ConsolidatedData " & _
                "(Pivot Analysis leaves it as it was)."
        End If
    End If
    EcmDone ws, ecm, filled, steps & IIf(fillNote <> "", vbCrLf & vbCrLf & fillNote, "")
    Exit Sub

Failed:
    EcmAutoExportOff
    EcmDone ws, ecm, filled, steps & vbCrLf & "Stopped by error " & Err.Number & ": " & Err.Description
End Sub

' Export Trx File back to asking for its export type.
Private Sub EcmAutoExportOff()
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!EcmSetAutoExport", "", False
End Sub

' The closing message, over every window, with Sheet1 in front.
Private Sub EcmDone(ByVal ws As Worksheet, ByVal ecm As String, ByVal filled As String, ByVal steps As String)
    Application.StatusBar = False
    On Error Resume Next
    ThisWorkbook.Activate
    ws.Activate
    On Error GoTo 0
    TopMostMsgBox "Case " & ecm & " from ECM" & vbCrLf & vbCrLf & "Sheet1: " & filled & vbCrLf & vbCrLf & _
        steps & vbCrLf & vbCrLf & "Check the fields before going on.", "Full case from ECM", vbInformation
End Sub

' <Desktop>\<ECM> with its Transaction Files and Pivot folders - the Desktop
' Export Trx File uses - made where missing.
Private Function EcmCaseFolder(ByVal FSO As Object, ByVal ecm As String) As String
    Dim root As String
    root = CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\" & ecm
    If Not FSO.FolderExists(root) Then FSO.CreateFolder root
    If Not FSO.FolderExists(root & "\Transaction Files") Then FSO.CreateFolder root & "\Transaction Files"
    If Not FSO.FolderExists(root & "\Pivot") Then FSO.CreateFolder root & "\Pivot"
    EcmCaseFolder = root
End Function

' The Excel files in a folder (not Excel's ~$ lock files), as "a.xlsx, b.xlsx".
Private Function EcmExcelFiles(ByVal folder As String) As String
    Dim f As String
    f = Dir$(folder & "\*.xls*")
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then EcmExcelFiles = EcmExcelFiles & IIf(EcmExcelFiles = "", "", ", ") & f
        f = Dir$()
    Loop
End Function

' The folders downloads may land in: Windows' Downloads folder (wherever it
' has been moved to), the profile's own Downloads folder and OneDrive's - a
' browser setting can point to any of them, and each is looked in.
Private Function EcmDownloadFolders() As Collection
    Static known As Collection
    Dim c As New Collection, p As Variant, s As String, FSO As Object
    If Not known Is Nothing Then
        Set EcmDownloadFolders = known
        Exit Function
    End If
    Set FSO = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    s = CreateObject("Shell.Application").Namespace(CVar("shell:Downloads")).Self.path
    For Each p In Array(s, Environ$("USERPROFILE") & "\Downloads", Environ$("OneDriveCommercial") & "\Downloads", _
                        Environ$("OneDrive") & "\Downloads")
        If Len(p) > 10 Then
            If FSO.FolderExists(CStr(p)) And Not InList(c, CStr(p)) Then c.Add CStr(p)
        End If
    Next p
    On Error GoTo 0
    If c.Count = 0 Then c.Add Environ$("USERPROFILE") & "\Downloads"
    Set known = c
    Set EcmDownloadFolders = c
End Function

' The first of them, for messages.
Private Function EcmDownloadsFolder() As String
    Dim c As Collection
    Set c = EcmDownloadFolders()
    EcmDownloadsFolder = c(1)
End Function

' "yyyymmddhhnnss" as a date (0 when it isn't one).
Private Function EcmStamp(ByVal s As String) As Date
    On Error Resume Next
    If Len(s) = 14 And IsNumeric(s) Then
        EcmStamp = DateSerial(CLng(Left$(s, 4)), CLng(Mid$(s, 5, 2)), CLng(Mid$(s, 7, 2))) + _
                   TimeSerial(CLng(Mid$(s, 9, 2)), CLng(Mid$(s, 11, 2)), CLng(Mid$(s, 13, 2)))
    End If
End Function

' Seconds since t0 (a Timer value), across midnight too.
Private Function EcmElapsed(ByVal t0 As Single) As Single
    EcmElapsed = Timer - t0
    If EcmElapsed < 0 Then EcmElapsed = EcmElapsed + 86400
End Function

' The case's transaction file in the download folders, once it has finished
' downloading. Waits 20 seconds for a file the floater named, 3 minutes for
' one it hasn't named yet (the case can arrive before its file) or while the
' browser is still downloading something; then asks for it. "" = none.
Private Function EcmFindDownload(ByVal ecm As String, ByVal trxName As String, ByVal trxAt As String) As String
    Dim dl As Variant, since As Date, t0 As Single, f As String, g As String, size0 As Double, size1 As Double
    Dim longest As Single, picked As Variant
    since = EcmStamp(trxAt)
    longest = IIf(trxName = "", 180, 20)
    size0 = -1
    t0 = Timer
    Do
        f = ""
        For Each dl In EcmDownloadFolders()
            g = EcmNewestDownload(CStr(dl), ecm, trxName, since)
            If g <> "" Then
                If f = "" Then
                    f = g
                ElseIf FileDateTime(g) > FileDateTime(f) Then
                    f = g
                End If
            End If
            If EcmDownloading(CStr(dl)) Then longest = 180
        Next dl
        If f <> "" Then
            size1 = -1
            On Error Resume Next
            size1 = FileLen(f)
            On Error GoTo 0
            If size1 > 0 And size1 = size0 Then Exit Do      ' there, and no longer growing
            size0 = size1
        Else
            size0 = -1
        End If
        If EcmElapsed(t0) > longest Then
            f = ""
            Exit Do
        End If
        Application.StatusBar = "ECM case " & ecm & ": waiting for its transaction file in Downloads ..."
        Application.Wait Now + TimeSerial(0, 0, 1)
        DoEvents
    Loop
    Application.StatusBar = False
    If f = "" Then
        On Error Resume Next
        AppActivate Application.caption
        On Error GoTo 0
        picked = Application.GetOpenFilename("ECM transaction file (*.zip;*.xlsx;*.xls;*.xlsm;*.csv)," & _
            "*.zip;*.xlsx;*.xls;*.xlsm;*.csv", , "Case " & ecm & ": pick its transaction file (not found in Downloads)")
        If VarType(picked) = vbString Then f = CStr(picked)
    End If
    EcmFindDownload = f
End Function

' A download still going in Downloads (Chrome / Edge .crdownload, Firefox
' .part) - one started in the last 3 minutes.
Private Function EcmDownloading(ByVal dl As String) As Boolean
    Dim f As String, pat As Variant
    On Error Resume Next
    For Each pat In Array("*.crdownload", "*.part", "*.partial")
        f = Dir$(dl & "\" & pat)
        Do While f <> ""
            If FileDateTime(dl & "\" & f) > Now - TimeSerial(0, 3, 0) Then EcmDownloading = True: Exit Function
            f = Dir$()
        Loop
    Next pat
End Function

' The case's file in Downloads: the name the floater saved it under (or the
' browser's "name (1).zip" when that name was taken), else the newest
' "<ECM>_..." zip / Excel / CSV file, else - when ECM's own name was kept -
' the newest such file saved since the floater asked for it.
Private Function EcmNewestDownload(ByVal dl As String, ByVal ecm As String, ByVal trxName As String, _
    ByVal since As Date) As String
    Dim f As String, base As String, ext As String, rest As String, p As Long, t As Date, bestT As Date, best As String
    If trxName <> "" Then
        p = InStrRev(trxName, ".")
        If p > 1 Then
            base = Left$(trxName, p - 1)
            ext = Mid$(trxName, p)
        Else
            base = trxName
            ext = ""
        End If
        f = Dir$(dl & "\" & base & "*")
        Do While f <> ""
            rest = Mid$(f, Len(base) + 1)
            If StrComp(rest, ext, vbTextCompare) = 0 Or EcmIsCopyName(rest, ext) Then
                t = FileDateTime(dl & "\" & f)
                If best = "" Or t > bestT Then best = dl & "\" & f: bestT = t
            End If
            f = Dir$()
        Loop
        If best <> "" Then
            EcmNewestDownload = best
            Exit Function
        End If
    End If
    If since > 0 Then
        best = EcmNewestOf(dl, ecm & "_*", since - TimeSerial(0, 1, 0))
    Else
        best = EcmNewestOf(dl, ecm & "_*", 0)
    End If
    If best = "" And trxName = "" And since > 0 Then best = EcmNewestOf(dl, "*", since - TimeSerial(0, 1, 0))
    EcmNewestDownload = best
End Function

' rest = " (1).zip" for ext ".zip" - the browser's name for a second copy.
Private Function EcmIsCopyName(ByVal rest As String, ByVal ext As String) As Boolean
    Dim inner As String
    If Len(rest) < Len(ext) + 4 Then Exit Function
    If StrComp(Right$(rest, Len(ext)), ext, vbTextCompare) <> 0 Then Exit Function
    inner = Left$(rest, Len(rest) - Len(ext))
    If Left$(inner, 2) = " (" And Right$(inner, 1) = ")" Then
        inner = Mid$(inner, 3, Len(inner) - 3)
        If Len(inner) > 0 Then EcmIsCopyName = (inner Like String(Len(inner), "#"))
    End If
End Function

' The newest zip / Excel / CSV file in folder matching Pattern, saved at or
' after since - not the ECM_... files the export browser button saves.
Private Function EcmNewestOf(ByVal folder As String, ByVal Pattern As String, ByVal since As Date) As String
    Dim f As String, ext As String, t As Date, bestT As Date
    f = Dir$(folder & "\" & Pattern)
    Do While f <> ""
        ext = LCase$(Mid$(f, InStrRev(f, ".") + 1))
        If (ext = "zip" Or ext Like "xls*" Or ext = "csv") And Not (f Like "ECM_Alert_Info*" Or f Like "ECM_Narratives*") And Left$(f, 2) <> "~$" Then
            t = FileDateTime(folder & "\" & f)
            If t >= since And (EcmNewestOf = "" Or t > bestT) Then EcmNewestOf = folder & "\" & f: bestT = t
        End If
        f = Dir$()
    Loop
End Function

' Puts the transaction file into Transaction Files: an Excel file is copied,
' a zip is unzipped and the Excel file(s) in it copied. Returns "" when done,
' otherwise what stopped it.
Private Function EcmPutTrxFile(ByVal FSO As Object, ByVal src As String, ByVal trxDir As String, _
    ByVal ecm As String) As String
    Dim ext As String, tmp As String, csvs As String, n As Long
    ext = LCase$(FSO.GetExtensionName(src))
    If ext Like "xls*" Then
        FSO.CopyFile src, trxDir & "\", False
        Exit Function
    End If
    If ext = "csv" Then
        FSO.CopyFile src, trxDir & "\", False
        EcmPutTrxFile = FSO.GetFileName(src) & " is a CSV file (copied into Transaction Files) - Export Trx File reads " & _
            "Excel files only: open it from there, save it as .xlsx in the same folder, then press Export Trx File."
        Exit Function
    End If
    If ext <> "zip" Then
        EcmPutTrxFile = FSO.GetFileName(src) & " is not a zip or Excel file."
        Exit Function
    End If
    tmp = Environ$("TEMP") & "\ECM_" & ecm & "_" & Format$(Now, "yyyymmddhhnnss")
    If Not EcmUnzip(FSO, src, tmp) Then
        EcmPutTrxFile = "Could not unzip " & FSO.GetFileName(src) & " - unzip it into " & trxDir & _
            " yourself, then press Export Trx File."
    Else
        n = EcmTakeFiles(FSO, FSO.GetFolder(tmp), trxDir, csvs)
        If n = 0 And csvs <> "" Then
            EcmPutTrxFile = FSO.GetFileName(src) & " holds " & csvs & " (copied into Transaction Files) - Export Trx File " & _
                "reads Excel files only: open it from there, save it as .xlsx in the same folder, then press Export Trx File."
        End If
    End If
    On Error Resume Next
    If FSO.FolderExists(tmp) Then FSO.DeleteFolder tmp, True
End Function

' Unzips zipPath into dest (made here) with Windows' own zip support; if
' that gives nothing, with Windows' tar. True when something came out.
Private Function EcmUnzip(ByVal FSO As Object, ByVal zipPath As String, ByVal dest As String) As Boolean
    Dim sh As Object, zf As Object, df As Object, want As Long, t0 As Single, size0 As Double, size1 As Double
    Dim steady As Long
    On Error Resume Next
    If Not FSO.FolderExists(dest) Then FSO.CreateFolder dest
    Set sh = CreateObject("Shell.Application")
    Set zf = sh.Namespace(CVar(zipPath))
    Set df = sh.Namespace(CVar(dest))
    If Not zf Is Nothing And Not df Is Nothing Then
        want = zf.items.Count
        df.CopyHere zf.items, 4 + 16 + 1024           ' no progress window, yes to all, no error boxes
        ' CopyHere returns before it has finished: wait until all of it is
        ' out and the size has stopped changing.
        size0 = -1
        t0 = Timer
        Do
            Application.StatusBar = "Unzipping " & FSO.GetFileName(zipPath) & " ..."
            Application.Wait Now + TimeSerial(0, 0, 1)
            DoEvents
            size1 = -2
            size1 = FSO.GetFolder(dest).Size
            If df.items.Count >= want And size1 = size0 Then steady = steady + 1 Else steady = 0
            size0 = size1
        Loop Until steady >= 2 Or EcmElapsed(t0) > 300
        Application.StatusBar = False
    End If
    If FSO.GetFolder(dest).Files.Count + FSO.GetFolder(dest).SubFolders.Count = 0 Then
        CreateObject("WScript.Shell").Run "tar -xf """ & zipPath & """ -C """ & dest & """", 0, True
    End If
    EcmUnzip = (FSO.GetFolder(dest).Files.Count + FSO.GetFolder(dest).SubFolders.Count > 0)
End Function

' Copies the Excel files under folder (its sub-folders too) into trxDir,
' leaving a file of the same name there alone; CSV files are copied too and
' listed in csvs. Returns how many Excel files there are.
Private Function EcmTakeFiles(ByVal FSO As Object, ByVal folder As Object, ByVal trxDir As String, _
    ByRef csvs As String) As Long
    Dim f As Object, sf As Object, ext As String
    For Each f In folder.Files
        ext = LCase$(FSO.GetExtensionName(f.Name))
        If (ext Like "xls*" Or ext = "csv") And Left$(f.Name, 2) <> "~$" Then
            If Not FSO.FileExists(trxDir & "\" & f.Name) Then FSO.CopyFile f.path, trxDir & "\", False
            If ext = "csv" Then
                csvs = csvs & IIf(csvs = "", "", ", ") & f.Name
            Else
                EcmTakeFiles = EcmTakeFiles + 1
            End If
        End If
    Next f
    For Each sf In folder.SubFolders
        EcmTakeFiles = EcmTakeFiles + EcmTakeFiles(FSO, sf, trxDir, csvs)
    Next sf
End Function

' The newest Excel file Export Trx File saved (in the case folder, or its
' Pivot folder for Pivot Analysis) since t0, or "".
Private Function EcmNewExport(ByVal FSO As Object, ByVal caseDir As String, ByVal t0 As Date) As String
    Dim folder As Variant, f As Object, bestT As Date
    On Error Resume Next
    For Each folder In Array(caseDir, caseDir & "\Pivot")
        For Each f In FSO.GetFolder(CStr(folder)).Files
            If InStr(1, f.Name, ".xls", vbTextCompare) > 0 And Left$(f.Name, 2) <> "~$" Then
                If f.DateLastModified >= t0 - TimeSerial(0, 0, 5) And f.DateLastModified > bestT Then
                    bestT = f.DateLastModified
                    EcmNewExport = f.Name
                End If
            End If
        Next f
    Next folder
End Function

' A short fingerprint of ConsolidatedData, to tell whether an export
' replaced it.
Private Function EcmCdSignature() As String
    Dim cd As Worksheet, ur As Range, n As Long
    On Error Resume Next
    Set cd = ThisWorkbook.Sheets("ConsolidatedData")
    If cd Is Nothing Then Exit Function
    Set ur = cd.UsedRange
    n = ur.Row + ur.Rows.Count - 1
    EcmCdSignature = ur.Address & "|" & CellStr(cd.Cells(2, 1).Value) & "|" & CellStr(cd.Cells(2, 2).Value) & "|" & _
        CellStr(cd.Cells(n, 1).Value) & "|" & CellStr(cd.Cells(n, 2).Value) & "|" & CellStr(cd.Cells(n, 3).Value)
End Function

' ConsolidatedData has rows of this Velocity Alert ID.
Private Function EcmCdHasAlert(ByVal alertId As String) As Boolean
    Dim cd As Worksheet, m As Variant, v As Variant, r As Long, lastR As Long
    On Error Resume Next
    alertId = Trim$(alertId)
    If alertId = "" Then Exit Function
    Set cd = ThisWorkbook.Sheets("ConsolidatedData")
    If cd Is Nothing Then Exit Function
    m = Application.Match("Velocity Alert ID", cd.Rows(1), 0)
    If IsError(m) Or IsEmpty(m) Then Exit Function
    lastR = cd.Cells(cd.Rows.Count, CLng(m)).End(xlUp).Row
    If lastR < 2 Then Exit Function
    If lastR = 2 Then
        EcmCdHasAlert = (StrComp(Trim$(CellStr(cd.Cells(2, CLng(m)).Value)), alertId, vbTextCompare) = 0)
        Exit Function
    End If
    v = cd.Range(cd.Cells(2, CLng(m)), cd.Cells(lastR, CLng(m))).Value
    For r = 1 To UBound(v, 1)
        If StrComp(Trim$(CellStr(v(r, 1))), alertId, vbTextCompare) = 0 Then EcmCdHasAlert = True: Exit Function
    Next r
End Function

' Sheet1 from the exported transactions. The alerted rows are ConsolidatedData's
' ("Is Alerted Transaction?" = Yes when the data says which); the non-alerted
' rows are its "No" rows and the EN export's Non Alerted Transaction sheet
' (naData, an array with its header row, or Empty).
'   Counterparties - the sampling rule: for each alert rule ("Alert
'   Information") the counterparty with the highest total amount (debit and
'   credit added), one each, at most 5; fewer than 3 is topped up with the
'   highest alerted amounts left, and when the alerted rows have no more
'   counterparties, with the non-alerted counterparties of the highest dollar
'   value. The picks are sorted by dollar value. Names that differ only in
'   reference codes count as one merchant, written as the merchant part, and
'   spellings of one name - AMAZON, AMAZ, AMZN, AMZON - are one counterparty
'   (EcmSimilarKey): amounts added, the biggest spelling written.
'   J18:J22 empty: the picks are written. Fewer than 3 names on Sheet1 (the
'   floater found fewer in the alerted list): topped up to 3 from the picks
'   and the rows sorted by dollar value, each name's other cells moving with
'   it. 3 or more: kept, with a line for any pick Sheet1 doesn't have.
'   Each counterparty's addresses: its side of its rows - DR: Beneficiary,
'   CR: Originator, the rule the export's Counterparty column uses - alerted
'   rows first, else non-alerted: the most frequent in T, others in X:Z.
'   The customer's addresses: the customer's side of the alerted rows (else
'   the non-alerted ones) - DR: Originator, CR: Beneficiary. The most frequent
'   is Customer Address (J14), in place of ECM's (kept only when there is
'   none); the others go to X14:Z14.
' Address cells are filled only when blank; an address that is only a
' country, or the same as one already there (case, punctuation, a country
' at the end, a missing zip or unit ignored), is left out. Returns what was
' filled.
Private Function EcmFillFromTransactions(ByVal ws As Worksheet, ByVal naData As Variant) As String
    Const MAX_PICKS As Long = 5
    Const MIN_PICKS As Long = 3
    Dim cd As Worksheet, data As Variant, nR As Long, nC As Long, r As Long, i As Long, j As Long, t As Long
    Dim cols As Variant, nT As Long, naR As Long, cAl As Long, anyYes As Boolean, flag As String
    Dim rKind() As Long, isAl() As Boolean, isNa() As Boolean, inAny() As Boolean
    Dim rCp() As String, rKey() As String, rRule() As String, rAmt() As Double, rCpAddr() As String, rCustAddr() As String
    Dim pairVal As Object, varVal As Object, naVar As Object, total As Object, naTot As Object, blank As Object
    Dim shown As Object, naShown As Object, ruleDone As Object, picked As Object, grp As Object
    Dim k As Variant, parts() As String, bestK As String, bestV As Double, tmpS As String, tmpD As Double, tmpL As Long
    Dim pickKey(1 To MAX_PICKS) As String, pickWhy(1 To MAX_PICKS) As String, pickName(1 To MAX_PICKS) As String
    Dim pickVal(1 To MAX_PICKS) As Double, pickSrc(1 To MAX_PICKS) As Long, nPick As Long
    Dim eName(1 To 10) As String, eVal(1 To 10) As Double, eWhy(1 To 10) As String, eRow(1 To 10) As Long, nE As Long
    Dim note As String, nm As String, wrote As String, gk As String, nHave As Long, onSheet As Boolean, missed As String
    Dim addrs As Collection

    On Error GoTo Failed
    Set cd = ThisWorkbook.Sheets("ConsolidatedData")
    nR = cd.UsedRange.Row + cd.UsedRange.Rows.Count - 1
    nC = cd.UsedRange.Column + cd.UsedRange.Columns.Count - 1
    If nR < 2 Or nC < 2 Then
        EcmFillFromTransactions = "Counterparties and addresses not filled - ConsolidatedData has no transactions."
        Exit Function
    End If
    data = cd.Range(cd.Cells(1, 1), cd.Cells(nR, nC)).Value
    cols = EcmCols(data)
    If cols(1) = 0 And (cols(5) = 0 Or cols(8) = 0) Then
        EcmFillFromTransactions = "Counterparties and addresses not filled - ConsolidatedData has no Counterparty " & _
            "(or Beneficiary / Originator Name) column."
        Exit Function
    End If
    If IsArray(naData) Then naR = UBound(naData, 1)

    ' Each row once - ConsolidatedData's, then the Non Alerted sheet's: its kind
    ' (1 alerted, 2 non-alerted, 0 neither), counterparty, rule, amount and the
    ' addresses on each side.
    nT = nR - 1
    If naR >= 2 Then nT = nT + naR - 1
    ReDim rKind(1 To nT): ReDim rCp(1 To nT): ReDim rKey(1 To nT): ReDim rRule(1 To nT)
    ReDim rAmt(1 To nT): ReDim rCpAddr(1 To nT): ReDim rCustAddr(1 To nT)
    ReDim isAl(1 To nT): ReDim isNa(1 To nT): ReDim inAny(1 To nT)
    cAl = cols(4)
    If cAl > 0 Then
        For r = 2 To nR
            If StrComp(Trim$(CellStr(data(r, cAl))), "Yes", vbTextCompare) = 0 Then anyYes = True: Exit For
        Next r
    End If
    For r = 2 To nR
        t = t + 1
        rKind(t) = 1
        If anyYes Then
            flag = Trim$(CellStr(data(r, cAl)))
            If StrComp(flag, "Yes", vbTextCompare) = 0 Then
                rKind(t) = 1
            ElseIf StrComp(flag, "No", vbTextCompare) = 0 Then
                rKind(t) = 2
            Else
                rKind(t) = 0
            End If
        End If
        EcmRowInfo data, r, cols, rCp(t), rRule(t), rAmt(t), rCpAddr(t), rCustAddr(t)
    Next r
    If naR >= 2 Then
        cols = EcmCols(naData)
        For r = 2 To naR
            t = t + 1
            rKind(t) = 2
            EcmRowInfo naData, r, cols, rCp(t), rRule(t), rAmt(t), rCpAddr(t), rCustAddr(t)
        Next r
    End If
    For t = 1 To nT
        If rCp(t) <> "" Then rKey(t) = EcmMerchantKey(rCp(t))
        isAl(t) = (rKind(t) = 1)
        isNa(t) = (rKind(t) = 2)
        inAny(t) = (rKind(t) <> 0)
    Next t

    ' Spellings of one counterparty - AMAZON, AMAZ, AMAZO, AMZN, AMZON, AMAZON MKTPL -
    ' count as one, alerted and non-alerted alike: each row carries its group's key.
    Set grp = EcmGroupKeys(inAny, rKey, rAmt, nT)
    For t = 1 To nT
        If inAny(t) And rKey(t) <> "" Then rKey(t) = grp(rKey(t))
    Next t

    ' Totals: per (rule, merchant), per merchant and per spelling over the
    ' alerted rows; per merchant and per spelling over the non-alerted ones.
    Set pairVal = EcmDict(): Set varVal = EcmDict(): Set total = EcmDict(): Set blank = EcmDict()
    Set naVar = EcmDict(): Set naTot = EcmDict()
    For t = 1 To nT
        If rKey(t) <> "" Then
            If rKind(t) = 1 Then
                k = rRule(t) & vbTab & rKey(t)
                pairVal(k) = pairVal(k) + rAmt(t)
                total(rKey(t)) = total(rKey(t)) + rAmt(t)
                k = rKey(t) & vbTab & rCp(t)
                varVal(k) = varVal(k) + rAmt(t)
            ElseIf rKind(t) = 2 Then
                naTot(rKey(t)) = naTot(rKey(t)) + rAmt(t)
                k = rKey(t) & vbTab & rCp(t)
                naVar(k) = naVar(k) + rAmt(t)
            End If
        ElseIf rKind(t) = 1 And rAmt(t) <> 0 Then
            blank(rRule(t)) = blank(rRule(t)) + rAmt(t)
        End If
    Next t
    Set shown = EcmShownNames(varVal)
    Set naShown = EcmShownNames(naVar)

    ' One per rule, highest first: each time the highest (rule, merchant) left
    ' whose rule has no pick yet and whose merchant isn't picked.
    Set ruleDone = EcmDict(): Set picked = EcmDict()
    Do While nPick < MAX_PICKS
        bestK = "": bestV = -1
        For Each k In pairVal.Keys
            parts = Split(k, vbTab)
            If Not ruleDone.Exists(parts(0)) And Not picked.Exists(parts(1)) Then
                If pairVal(k) > bestV Then bestV = pairVal(k): bestK = k
            End If
        Next k
        If bestK = "" Then Exit Do
        parts = Split(bestK, vbTab)
        ruleDone(parts(0)) = parts(1)
        picked(parts(1)) = True
        nPick = nPick + 1
        pickKey(nPick) = parts(1)
        pickWhy(nPick) = "top of " & parts(0)
        pickVal(nPick) = total(parts(1))
        pickName(nPick) = CStr(shown(parts(1)))
        pickSrc(nPick) = 1
    Loop
    ' Fewer than 3: the highest alerted amounts left, any rule ...
    Do While nPick < MIN_PICKS
        bestK = "": bestV = -1
        For Each k In pairVal.Keys
            parts = Split(k, vbTab)
            If Not picked.Exists(parts(1)) Then
                If pairVal(k) > bestV Then bestV = pairVal(k): bestK = k
            End If
        Next k
        If bestK = "" Then Exit Do
        parts = Split(bestK, vbTab)
        picked(parts(1)) = True
        nPick = nPick + 1
        pickKey(nPick) = parts(1)
        pickWhy(nPick) = "next highest, " & parts(0)
        pickVal(nPick) = total(parts(1))
        pickName(nPick) = CStr(shown(parts(1)))
        pickSrc(nPick) = 1
    Loop
    ' ... and when the alerted rows have no more, the non-alerted counterparties
    ' of the highest dollar value.
    Do While nPick < MIN_PICKS
        bestK = "": bestV = -1
        For Each k In naTot.Keys
            If Not picked.Exists(k) Then
                If naTot(k) > bestV Then bestV = naTot(k): bestK = k
            End If
        Next k
        If bestK = "" Then Exit Do
        picked(bestK) = True
        nPick = nPick + 1
        pickKey(nPick) = bestK
        pickWhy(nPick) = "non-alerted, by dollar value"
        pickVal(nPick) = naTot(bestK)
        pickName(nPick) = CStr(naShown(bestK))
        pickSrc(nPick) = 2
    Loop
    ' Why there are fewer than 3, for the summary.
    If nPick < MIN_PICKS Then
        missed = vbCrLf & "   Only " & nPick & " counterpart" & IIf(nPick = 1, "y", "ies") & ": " & _
            IIf(naTot.Count = 0, "there are no non-alerted transactions in the alerted months (the EN export's " & _
            "Non Alerted sheet) to add from.", "no more counterparties to add.")
    End If
    ' The picks sorted by dollar value.
    For i = 1 To nPick - 1
        For j = i + 1 To nPick
            If pickVal(j) > pickVal(i) Then
                tmpS = pickKey(i): pickKey(i) = pickKey(j): pickKey(j) = tmpS
                tmpS = pickWhy(i): pickWhy(i) = pickWhy(j): pickWhy(j) = tmpS
                tmpS = pickName(i): pickName(i) = pickName(j): pickName(j) = tmpS
                tmpD = pickVal(i): pickVal(i) = pickVal(j): pickVal(j) = tmpD
                tmpL = pickSrc(i): pickSrc(i) = pickSrc(j): pickSrc(j) = tmpL
            End If
        Next j
    Next i

    For i = 18 To 22
        If Trim$(CellStr(ws.Range("J" & i).Value)) <> "" Then nHave = nHave + 1
    Next i
    If nHave = 0 Then
        For i = 1 To nPick
            PutCaseValue ws, "J" & (17 + i), pickName(i)
            note = note & vbCrLf & "   " & i & ". " & pickName(i) & "  " & Format$(pickVal(i), "#,##0.00") & _
                "  (" & pickWhy(i) & ")" & EcmOtherSpellings(IIf(pickSrc(i) = 1, varVal, naVar), pickKey(i), pickName(i))
        Next i
        For Each k In blank.Keys
            If ruleDone.Exists(k) Then
                If blank(k) > pairVal(k & vbTab & ruleDone(k)) Then
                    note = note & vbCrLf & "   Note: " & Format$(blank(k), "#,##0.00") & " in '" & k & _
                        "' has no counterparty name - check it."
                End If
            End If
        Next k
        If nPick = 0 Then note = vbCrLf & "   none - the transactions have no counterparty names."
        note = "Counterparties from the exported transactions, by dollar value (" & ruleDone.Count & " alert rule" & _
            IIf(ruleDone.Count = 1, "", "s") & "):" & note & missed
    ElseIf nHave < MIN_PICKS Then
        ' Fewer than 3 on Sheet1: topped up from the picks it doesn't have, then
        ' all sorted by dollar value.
        For i = 18 To 22
            nm = Trim$(CellStr(ws.Range("J" & i).Value))
            If nm <> "" Then
                nE = nE + 1
                eName(nE) = nm
                eRow(nE) = i
                eWhy(nE) = "on Sheet1"
                gk = EcmGroupOf(grp, EcmMerchantKey(nm))
                If total.Exists(gk) Then
                    eVal(nE) = total(gk)
                ElseIf naTot.Exists(gk) Then
                    eVal(nE) = naTot(gk)
                End If
            End If
        Next i
        For i = 1 To nPick
            If nE >= MIN_PICKS Then Exit For
            onSheet = False
            For j = 1 To nE
                If EcmGroupOf(grp, EcmMerchantKey(eName(j))) = pickKey(i) Then onSheet = True
            Next j
            If Not onSheet Then
                nE = nE + 1
                eName(nE) = pickName(i)
                eVal(nE) = pickVal(i)
                eWhy(nE) = "added: " & pickWhy(i)
                eRow(nE) = 0
            End If
        Next i
        For i = 1 To nE - 1
            For j = i + 1 To nE
                If eVal(j) > eVal(i) Then
                    tmpS = eName(i): eName(i) = eName(j): eName(j) = tmpS
                    tmpS = eWhy(i): eWhy(i) = eWhy(j): eWhy(j) = tmpS
                    tmpD = eVal(i): eVal(i) = eVal(j): eVal(j) = tmpD
                    tmpL = eRow(i): eRow(i) = eRow(j): eRow(j) = tmpL
                End If
            Next j
        Next i
        If nE > nHave Then EcmRewriteCps ws, eName, eRow, nE
        note = "Counterparties - " & nHave & " from the ECM panel, " & IIf(nE > nHave, "topped up to " & nE & _
            " and sorted by dollar value:", "nothing to add:")
        For i = 1 To nE
            note = note & vbCrLf & "   " & i & ". " & eName(i) & "  " & Format$(eVal(i), "#,##0.00") & "  (" & eWhy(i) & ")"
        Next i
        If nE < MIN_PICKS Then note = note & missed
    Else
        missed = ""
        note = "Counterparties already on Sheet1 were kept."
        For i = 1 To nPick
            onSheet = False
            For j = 18 To 22
                nm = Trim$(CellStr(ws.Range("J" & j).Value))
                If nm <> "" Then
                    If EcmGroupOf(grp, EcmMerchantKey(nm)) = pickKey(i) Then onSheet = True
                End If
            Next j
            If Not onSheet Then
                missed = missed & vbCrLf & "      " & pickName(i) & "  " & Format$(pickVal(i), "#,##0.00") & _
                    "  (" & pickWhy(i) & ")"
            End If
        Next i
        If missed <> "" Then
            note = note & vbCrLf & "   From the exported transactions the sampling rule would also pick (not on Sheet1):" & missed
        End If
    End If

    For i = 18 To 22
        nm = Trim$(CellStr(ws.Range("J" & i).Value))
        If nm <> "" Then
            gk = EcmGroupOf(grp, EcmMerchantKey(nm))
            Set addrs = EcmAddrsFor(gk, isAl, rKey, rCpAddr, nT)
            If addrs.Count = 0 Then Set addrs = EcmAddrsFor(gk, isNa, rKey, rCpAddr, nT)
            wrote = EcmPutAddresses(ws, "T" & i, Array("X" & i, "Y" & i, "Z" & i), addrs, "")
            If wrote <> "" Then note = note & vbCrLf & "   " & nm & ": " & wrote
        End If
    Next i
    ' The customer's addresses from the transactions - its side of the alerted rows, else of the
    ' non-alerted ones: the most frequent is Customer Address (J14), in place of ECM's, which is
    ' kept only when the transactions have none; the others go to X14:Z14.
    Set addrs = EcmAddrsFor("", isAl, rKey, rCustAddr, nT)
    If addrs.Count = 0 Then Set addrs = EcmAddrsFor("", isNa, rKey, rCustAddr, nT)
    nm = Trim$(CellStr(ws.Range("J14").Value))
    If addrs.Count > 0 Then
        If Not EcmSameAddrKey(EcmAddrKey(nm), EcmAddrKey(CStr(addrs(1)))) Then
            PutCaseValue ws, "J14", CStr(addrs(1))
            note = note & vbCrLf & "Customer Address from the transactions: " & addrs(1) & _
                IIf(nm <> "", "  (ECM had: " & nm & ")", "")
        End If
    ElseIf nm <> "" Then
        note = note & vbCrLf & "Customer Address: the transactions have none - ECM's is kept."
    End If
    wrote = EcmPutAddresses(ws, "", Array("X14", "Y14", "Z14"), addrs, CellStr(ws.Range("J14").Value))
    If wrote <> "" Then note = note & vbCrLf & "Customer: " & wrote
    EcmFillFromTransactions = note
    Exit Function

Failed:
    EcmFillFromTransactions = note & IIf(note <> "", vbCrLf, "") & "Filling from the transactions stopped: error " & _
        Err.Number & " - " & Err.Description
End Function

' The columns a transactions sheet (d, header in row 1) has, 0 for a missing
' one: Alert Information, Counterparty, Transaction Amount, Dr Cr, Is Alerted
' Transaction?, Beneficiary Name / Address / Country, Originator Name /
' Address / Country.
Private Function EcmCols(ByRef d As Variant) As Variant
    Dim n As Long
    n = UBound(d, 2)
    EcmCols = Array(EcmCol(d, n, "Alert Information"), EcmCol(d, n, "Counterparty"), EcmCol(d, n, "Transaction Amount"), _
        EcmCol(d, n, "Dr Cr"), EcmCol(d, n, "Is Alerted Transaction"), EcmCol(d, n, "Beneficiary Name"), _
        EcmCol(d, n, "Beneficiary Address"), EcmCol(d, n, "Beneficiary Country"), EcmCol(d, n, "Originator Name"), _
        EcmCol(d, n, "Originator Address"), EcmCol(d, n, "Originator Country"))
End Function

' One transaction row: its counterparty (the Counterparty column, else DR:
' Beneficiary Name, CR: Originator Name - the export's rule), rule, amount, and
' the address on the counterparty's side and on the customer's.
Private Sub EcmRowInfo(ByRef d As Variant, ByVal r As Long, ByVal c As Variant, ByRef cp As String, _
    ByRef rule As String, ByRef amt As Double, ByRef cpAddr As String, ByRef custAddr As String)
    Dim isDr As Boolean
    If c(3) > 0 Then isDr = (UCase$(Trim$(CellStr(d(r, c(3))))) = "DR")
    If c(1) > 0 Then
        cp = Trim$(CellStr(d(r, c(1))))
    ElseIf isDr Then
        If c(5) > 0 Then cp = Trim$(CellStr(d(r, c(5))))
    Else
        If c(8) > 0 Then cp = Trim$(CellStr(d(r, c(8))))
    End If
    If c(0) > 0 Then rule = Trim$(CellStr(d(r, c(0))))
    If rule = "" Then rule = "(no rule)"
    If c(2) > 0 Then amt = Abs(EcmNum(d(r, c(2))))
    If isDr Then
        cpAddr = EcmAddress(d, r, c(6), c(7))
        custAddr = EcmAddress(d, r, c(9), c(10))
    Else
        cpAddr = EcmAddress(d, r, c(9), c(10))
        custAddr = EcmAddress(d, r, c(6), c(7))
    End If
End Sub

' Merchant key -> the name written for it: the merchant part of its biggest
' spelling (spell: "key<Tab>spelling" -> amount).
Private Function EcmShownNames(ByVal spell As Object) As Object
    Dim out As Object, best As Object, k As Variant, parts() As String
    Set out = EcmDict()
    Set best = EcmDict()
    For Each k In spell.Keys
        parts = Split(k, vbTab)
        If Not best.Exists(parts(0)) Then best(parts(0)) = -1
        If spell(k) > best(parts(0)) Then
            best(parts(0)) = spell(k)
            out(parts(0)) = EcmMerchantName(parts(1))
        End If
    Next k
    Set EcmShownNames = out
End Function

' Writes counterparties to J18 down in the order given; a name already on
' Sheet1 (eRow > 0) takes its row's other cells - T and V:AB - with it.
Private Sub EcmRewriteCps(ByVal ws As Worksheet, ByRef eName() As String, ByRef eRow() As Long, ByVal nE As Long)
    Dim keep() As Variant, i As Long, c As Long, evts As Boolean, cl As Variant, moved As Variant
    moved = Array("T", "V", "W", "X", "Y", "Z", "AA", "AB")
    ReDim keep(1 To nE, 0 To 7)
    For i = 1 To nE
        If eRow(i) > 0 Then
            For c = 0 To 7
                keep(i, c) = ws.Range(moved(c) & eRow(i)).Value
            Next c
        End If
    Next i
    evts = Application.EnableEvents
    Application.EnableEvents = False
    On Error Resume Next
    ThisWorkbook.Unprotect Password:="p7ss"
    ws.Unprotect Password:="p7ss"
    ws.Range("J18:J22,T18:T22,V18:AB22").Value = ""
    On Error GoTo 0
    Application.EnableEvents = True
    For i = 1 To nE
        If i > 5 Then Exit For
        PutCaseValue ws, "J" & (17 + i), eName(i)
        If eRow(i) > 0 Then
            For c = 0 To 7
                cl = moved(c)
                If cl = "V" Then
                    If Not IsEmpty(keep(i, c)) Then
                        On Error Resume Next
                        ws.Unprotect Password:="p7ss"
                        ws.Range("V" & (17 + i)).Value = keep(i, c)
                        On Error GoTo 0
                    End If
                ElseIf Trim$(CellStr(keep(i, c))) <> "" Then
                    PutCaseValue ws, cl & (17 + i), CellStr(keep(i, c))
                End If
            Next c
        End If
    Next i
    Application.EnableEvents = evts
End Sub

' The EN export's Non Alerted Transaction sheet - in the "...Combined Alerted &
' Non Alerted Transactions" file it saved in the case folder - as an array
' with its header row; Empty when there is none (or it holds only a note).
' The export leaves that file open and it stays open (v4.6): the open copy is
' found by its file name, because on a Desktop kept in OneDrive Excel gives an
' open file's FullName as a web address, not its folder path. Only a copy
' opened here is closed again.
Private Function EcmNonAlertedRows(ByVal caseDir As String) As Variant
    Dim path As String, combinedName As String, wb As Workbook, opened As Boolean
    Dim sh As Worksheet, nR As Long, nC As Long
    On Error GoTo Done
    path = EcmNewestOf(caseDir, "*_Combined Alerted & Non Alerted Transactions.xls*", 0)
    If path = "" Then Exit Function
    combinedName = Mid$(path, InStrRev(path, "\") + 1)
    For Each wb In Workbooks
        If StrComp(wb.Name, combinedName, vbTextCompare) = 0 Then Exit For
    Next wb
    If wb Is Nothing Then
        Set wb = Workbooks.Open(path, ReadOnly:=True, UpdateLinks:=False)
        opened = True
    End If
    Set sh = wb.Sheets("Non Alerted Transaction")
    nR = sh.UsedRange.Row + sh.UsedRange.Rows.Count - 1
    nC = sh.UsedRange.Column + sh.UsedRange.Columns.Count - 1
    If nR >= 2 And nC >= 2 Then EcmNonAlertedRows = sh.Range(sh.Cells(1, 1), sh.Cells(nR, nC)).Value
Done:
    On Error Resume Next
    If opened Then wb.Close SaveChanges:=False
End Function

' Groups the counterparty keys of the counting rows that are spellings of one
' counterparty (EcmSimilarKey), biggest total amount first, so a group's key is
' its biggest spelling's. Returns key -> group key.
Private Function EcmGroupKeys(ByRef useRow() As Boolean, ByRef rKey() As String, ByRef rAmt() As Double, _
    ByVal nR As Long) As Object
    Dim tot As Object, out As Object, ks() As String, vs() As Double, n As Long, i As Long, j As Long
    Dim r As Long, k As Variant, keepS As String, keepD As Double, rep As String
    Set tot = EcmDict()
    Set out = EcmDict()
    For r = LBound(rKey) To UBound(rKey)
        If useRow(r) And rKey(r) <> "" Then tot(rKey(r)) = tot(rKey(r)) + rAmt(r)
    Next r
    n = tot.Count
    If n > 0 Then
        ReDim ks(1 To n): ReDim vs(1 To n)
        For Each k In tot.Keys
            i = i + 1
            ks(i) = k
            vs(i) = tot(k)
        Next k
        For i = 2 To n                                ' biggest first
            keepS = ks(i): keepD = vs(i)
            j = i - 1
            Do While j >= 1
                If vs(j) >= keepD Then Exit Do
                ks(j + 1) = ks(j): vs(j + 1) = vs(j)
                j = j - 1
            Loop
            ks(j + 1) = keepS: vs(j + 1) = keepD
        Next i
        For i = 1 To n                                ' each joins the first bigger spelling it matches
            rep = ""
            For j = 1 To i - 1
                If EcmSimilarKey(ks(i), ks(j)) Then
                    rep = out(ks(j))
                    Exit For
                End If
            Next j
            If rep = "" Then rep = ks(i)
            out(ks(i)) = rep
        Next i
    End If
    Set EcmGroupKeys = out
End Function

' The group key for a counterparty name on Sheet1: its own group, else the
' group of the first (biggest) spelling it matches, else its own key.
Private Function EcmGroupOf(ByVal grp As Object, ByVal key As String) As String
    Dim k As Variant
    If key = "" Then Exit Function
    If grp.Exists(key) Then
        EcmGroupOf = grp(key)
        Exit Function
    End If
    For Each k In grp.Keys
        If EcmSimilarKey(key, CStr(k)) Then
            EcmGroupOf = grp(k)
            Exit Function
        End If
    Next k
    EcmGroupOf = key
End Function

' Two counterparty keys (EcmMerchantKey) that are spellings of one name: the
' same first letter, and the shorter (4 or more letters) begins the longer -
' AMAZ, AMAZO, AMAZON MKTPL and AMAZON - or, vowels left out, one begins the
' other - AMZN, AMZON and AMAZON (all AMZN). JOHN SMITH and JOAN SMITH stay
' apart.
Private Function EcmSimilarKey(ByVal a As String, ByVal b As String) As Boolean
    Dim s As String, l As String, ks As String, kl As String
    If a = "" Or b = "" Then Exit Function
    If a = b Then
        EcmSimilarKey = True
        Exit Function
    End If
    If Left$(a, 1) <> Left$(b, 1) Then Exit Function
    If Len(a) <= Len(b) Then s = a: l = b Else s = b: l = a
    If Len(s) >= 4 And Left$(l, Len(s)) = s Then
        EcmSimilarKey = True
        Exit Function
    End If
    ks = EcmSkeleton(a): kl = EcmSkeleton(b)
    If Len(ks) > Len(kl) Then s = ks: ks = kl: kl = s
    EcmSimilarKey = (Len(ks) >= 4 And Left$(kl, Len(ks)) = ks)
End Function

' A key's first letter and its consonants, a letter repeated once - AMAZON,
' AMZON and AMZN all give AMZN.
Private Function EcmSkeleton(ByVal k As String) As String
    Dim i As Long, ch As String, out As String
    If k = "" Then Exit Function
    out = Left$(k, 1)
    For i = 2 To Len(k)
        ch = Mid$(k, i, 1)
        If InStr(1, "AEIOUY", ch, vbBinaryCompare) = 0 Then
            If ch <> Right$(out, 1) Then out = out & ch
        End If
    Next i
    EcmSkeleton = out
End Function

' "  - also as AMZN Mktp US, AMAZON MKTPL" - a picked counterparty's other
' spellings, for the summary.
Private Function EcmOtherSpellings(ByVal varVal As Object, ByVal gk As String, ByVal shownName As String) As String
    Dim k As Variant, parts() As String, nm As String, seen As String, n As Long, out As String
    seen = "|" & UCase$(shownName) & "|"
    For Each k In varVal.Keys
        parts = Split(k, vbTab)
        If StrComp(parts(0), gk, vbTextCompare) = 0 Then
            nm = EcmMerchantName(parts(1))
            If InStr(1, seen, "|" & UCase$(nm) & "|", vbBinaryCompare) = 0 Then
                seen = seen & UCase$(nm) & "|"
                n = n + 1
                If n <= 3 Then out = out & IIf(out = "", "", ", ") & nm
            End If
        End If
    Next k
    If n > 0 Then EcmOtherSpellings = "  - also as " & out & IIf(n > 3, " and " & (n - 3) & " more", "")
End Function

' The distinct addresses in rAddr of the counting rows of one merchant (key)
' - all counting rows when key is "" - most frequent first.
Private Function EcmAddrsFor(ByVal key As String, ByRef useRow() As Boolean, ByRef rKey() As String, _
    ByRef rAddr() As String, ByVal nR As Long) As Collection
    Dim addrKeys() As String, addrTexts() As String, addrCounts() As Long, done() As Boolean
    Dim n As Long, r As Long, j As Long, best As Long, k As String, out As New Collection
    ReDim addrKeys(1 To 1): ReDim addrTexts(1 To 1): ReDim addrCounts(1 To 1)
    For r = LBound(rKey) To UBound(rKey)
        If useRow(r) And rAddr(r) <> "" Then
            If key = "" Or rKey(r) = key Then
                k = EcmAddrKey(rAddr(r))
                For j = 1 To n
                    If EcmSameAddrKey(addrKeys(j), k) Then Exit For
                Next j
                If j > n Then
                    n = n + 1
                    ReDim Preserve addrKeys(1 To n): ReDim Preserve addrTexts(1 To n): ReDim Preserve addrCounts(1 To n)
                    addrKeys(n) = k
                    addrTexts(n) = rAddr(r)
                End If
                addrCounts(j) = addrCounts(j) + 1
            End If
        End If
    Next r
    If n > 0 Then
        ReDim done(1 To n)
        For r = 1 To n
            best = 0
            For j = 1 To n
                If Not done(j) Then
                    If best = 0 Then
                        best = j
                    ElseIf addrCounts(j) > addrCounts(best) Then
                        best = j
                    End If
                End If
            Next j
            done(best) = True
            out.Add addrTexts(best)
        Next r
    End If
    Set EcmAddrsFor = out
End Function

' Writes addresses from list into blank cells - mainCell first (when given),
' then the others - leaving out any the row already has (or alsoHave).
' Returns what was written, e.g. "address + 2 other addresses (X:Z)".
Private Function EcmPutAddresses(ByVal ws As Worksheet, ByVal mainCell As String, ByVal others As Variant, _
    ByVal list As Collection, ByVal alsoHave As String) As String
    Dim have As New Collection, a As Variant, c As Variant, h As Variant, k As String, slot As String
    Dim dup As Boolean, nMain As Long, nOther As Long
    If Trim$(alsoHave) <> "" Then have.Add EcmAddrKey(alsoHave)
    If mainCell <> "" Then
        If Trim$(CellStr(ws.Range(mainCell).Value)) <> "" Then have.Add EcmAddrKey(CellStr(ws.Range(mainCell).Value))
    End If
    For Each c In others
        If Trim$(CellStr(ws.Range(CStr(c)).Value)) <> "" Then have.Add EcmAddrKey(CellStr(ws.Range(CStr(c)).Value))
    Next c
    For Each a In list
        k = EcmAddrKey(CStr(a))
        dup = False
        For Each h In have
            If EcmSameAddrKey(CStr(h), k) Then dup = True: Exit For
        Next h
        If Not dup Then
            slot = ""
            If mainCell <> "" Then
                If Trim$(CellStr(ws.Range(mainCell).Value)) = "" Then slot = mainCell
            End If
            If slot = "" Then
                For Each c In others
                    If Trim$(CellStr(ws.Range(CStr(c)).Value)) = "" Then slot = CStr(c): Exit For
                Next c
            End If
            If slot = "" Then Exit For
            PutCaseValue ws, slot, CStr(a)
            have.Add k
            If slot = mainCell Then nMain = nMain + 1 Else nOther = nOther + 1
        End If
    Next a
    If nMain > 0 Then EcmPutAddresses = "address"
    If nOther > 0 Then
        EcmPutAddresses = EcmPutAddresses & IIf(nMain > 0, " + ", "") & nOther & " other address" & _
            IIf(nOther > 1, "es", "") & " (" & Left$(others(LBound(others)), 1) & ":" & _
            Left$(others(UBound(others)), 1) & ")"
    End If
End Function

' An address cell of row r, with its country added when it doesn't end with
' it; "" for a blank, a country alone or "N/A".
Private Function EcmAddress(ByRef data As Variant, ByVal r As Long, ByVal cA As Long, ByVal cC As Long) As String
    Dim a As String, cty As String
    If cA = 0 Then Exit Function
    a = Application.WorksheetFunction.Trim(Replace(Replace(CellStr(data(r, cA)), vbCr, " "), vbLf, " "))
    If cC > 0 Then cty = Trim$(CellStr(data(r, cC)))
    If a = "" Or EcmCountryOnly(a) Then Exit Function
    Select Case AddrKey(a)
        Case "NA", "NONE", "UNKNOWN", "NULL", "BLANK"
            Exit Function
    End Select
    If cty <> "" And AddrKey(cty) <> "" Then
        If Right$(AddrKey(a), Len(AddrKey(cty))) <> AddrKey(cty) Then a = a & ", " & cty
    End If
    EcmAddress = a
End Function

Private Function EcmCountryOnly(ByVal a As String) As Boolean
    Dim k As String
    k = AddrKey(a)
    EcmCountryOnly = (Len(k) <= 3 Or k = "UNITEDSTATES" Or k = "UNITEDSTATESOFAMERICA" Or k = "UNITEDKINGDOM")
End Function

' An address for comparing: letters and digits only, without a country (or
' state) code at the end - "12 Main St, Springfield, IL 62701, US" and
' "12 MAIN ST SPRINGFIELD IL 62701" give the same.
Private Function EcmAddrKey(ByVal a As String) As String
    Dim s As String, i As Long, ch As String, w() As String, n As Long, suffix As Variant
    s = UCase$(a)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch Like "[A-Z0-9]") Then Mid(s, i, 1) = " "
    Next i
    s = Application.WorksheetFunction.Trim(s)
    For Each suffix In Array(" UNITED STATES OF AMERICA", " UNITED STATES", " USA", " US")
        If Len(s) > Len(suffix) And Right$(s, Len(suffix)) = suffix Then
            s = Left$(s, Len(s) - Len(suffix))
            Exit For
        End If
    Next suffix
    w = Split(s, " ")
    n = UBound(w)
    If n >= 2 Then
        If w(n) Like "[A-Z][A-Z]" Or w(n) Like "[A-Z][A-Z][A-Z]" Then s = Left$(s, Len(s) - Len(w(n)) - 1)
    End If
    EcmAddrKey = Replace(s, " ", "")
End Function

' The same address: equal keys, or one holds all of the other.
Private Function EcmSameAddrKey(ByVal a As String, ByVal b As String) As Boolean
    If a = "" Or b = "" Then Exit Function
    If a = b Then
        EcmSameAddrKey = True
    ElseIf Len(a) > Len(b) Then
        EcmSameAddrKey = (Len(b) >= 8 And InStr(1, a, b, vbBinaryCompare) > 0)
    Else
        EcmSameAddrKey = (Len(a) >= 8 And InStr(1, b, a, vbBinaryCompare) > 0)
    End If
End Function

' A row-1 header's column in data: the exact name first, then one that
' starts with it. 0 when there is none.
Private Function EcmCol(ByRef data As Variant, ByVal nC As Long, ByVal head As String) As Long
    Dim c As Long, h As String
    For c = 1 To nC
        If StrComp(Trim$(CellStr(data(1, c))), head, vbTextCompare) = 0 Then EcmCol = c: Exit Function
    Next c
    For c = 1 To nC
        h = Trim$(CellStr(data(1, c)))
        If Len(h) > Len(head) And StrComp(Left$(h, Len(head)), head, vbTextCompare) = 0 Then EcmCol = c: Exit Function
    Next c
End Function

Private Function EcmDict() As Object
    Set EcmDict = CreateObject("Scripting.Dictionary")
    EcmDict.CompareMode = vbTextCompare
End Function

' An amount cell as a number ("$1,234.50", "(12.00)" and blanks too).
Private Function EcmNum(ByVal v As Variant) As Double
    Dim s As String, neg As Boolean
    If IsError(v) Then Exit Function
    If IsNumeric(v) And Not IsEmpty(v) Then EcmNum = CDbl(v): Exit Function
    s = Trim$(CStr(v))
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then neg = True: s = Mid$(s, 2, Len(s) - 2)
    s = Replace(Replace(Replace(s, "$", ""), ",", ""), " ", "")
    If IsNumeric(s) Then EcmNum = CDbl(s)
    If neg Then EcmNum = -EcmNum
End Function

' A counterparty name safe for file names, merging and searches: characters
' Windows forbids in file names become a space, other punctuation goes;
' letters (accented too), digits, spaces, hyphens and "&" stay, and a dot
' inside a word ("Amazon.com").
Private Function EcmCleanCpName(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9-]" Or ch = " " Or ch = "&" Then
            out = out & ch
        ElseIf ch = "." And i > 1 And i < Len(s) Then
            If Mid$(s, i - 1, 1) Like "[A-Za-z0-9]" And Mid$(s, i + 1, 1) Like "[A-Za-z0-9]" Then out = out & ch
        ElseIf AscW(ch) >= 192 And (UCase$(ch) <> LCase$(ch) Or AscW(ch) >= 12288) Then
            out = out & ch
        ElseIf InStr("\/:*?""<>|" & vbTab & vbCr & vbLf, ch) > 0 Then
            out = out & " "
        End If
    Next i
    out = Application.WorksheetFunction.Trim(out)
    Do While Left$(out, 1) = "-": out = Trim$(Mid$(out, 2)): Loop
    Do While Right$(out, 1) = "-": out = Trim$(Left$(out, Len(out) - 1)): Loop
    EcmCleanCpName = out
End Function

' A counterparty name without the codes around it: after the first word, a
' word with a digit goes, and so does a letters-only code after * or #; a code
' after a dot goes too, and codes joined to the name with hyphens; a first
' word that is a number code goes as well. "AMAZON MKTPL*2K4L39RT2" ->
' AMAZON MKTPL, "Amazon.QXZKWPRTB" -> Amazon, "ABA123456789-9F3E7A...-AMAZON"
' -> AMAZON, "THE HOME DEPOT #0816" -> THE HOME DEPOT, "7-ELEVEN 39484" ->
' 7-ELEVEN; "Amazon.com", "WAL-MART" and "PAYPAL *JOHNSMITH" stay. The name
' as it is when it has no such code. (The same rule as the ECM floater's.)
Private Function EcmStripCodes(ByVal s As String) As String
    Dim i As Long, ch As String, tok As String, kept As String, out As String
    Dim afterMark As Boolean, cut As Boolean
    s = Trim$(Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " "))
    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = " "
        If ch = " " Or ch = "*" Or ch = "#" Then
            If tok <> "" Then
                kept = EcmKeepWord(tok, Trim$(out) = "", afterMark)
                If kept <> tok Then cut = True
                If kept <> "" Then out = out & " " & kept
                tok = ""
                afterMark = False
            End If
            If ch <> " " Then afterMark = True
        Else
            tok = tok & ch
        End If
    Next i
    If cut And Trim$(out) <> "" Then EcmStripCodes = Trim$(out) Else EcmStripCodes = s
End Function

' One word of a counterparty name, without a code after a dot or codes joined
' with hyphens; "" when the word itself is a code - the first word kept so far
' (isFirst) only when it is a number code (EcmDigitCode), any other with a
' digit in it, or a letters-only code straight after * or #.
Private Function EcmKeepWord(ByVal w As String, ByVal isFirst As Boolean, ByVal afterMark As Boolean) As String
    Dim p As Long, tail As String, parts() As String, i As Long, keep As String, pt As String
    p = InStrRev(w, ".")
    If p > 1 And p < Len(w) Then
        tail = Mid$(w, p + 1)
        If (tail Like "*#*" And Len(tail) >= 3) Or EcmLooksCode(tail) Then w = Left$(w, p - 1)
    End If
    ' Codes joined to the name with hyphens: ABA123456789-9F3E7A...-AMAZON -> AMAZON.
    If InStr(w, "-") > 0 Then
        parts = Split(w, "-")
        For i = 0 To UBound(parts)
            pt = parts(i)
            If pt <> "" Then
                If isFirst And keep = "" Then
                    If Not EcmDigitCode(pt) Then keep = pt
                ElseIf Not ((pt Like "*#*" And Len(pt) >= 3) Or EcmLooksCode(pt)) Then
                    keep = keep & IIf(keep = "", "", "-") & pt
                End If
            End If
        Next i
        w = keep
        If w = "" Then Exit Function
    End If
    If isFirst Then
        If EcmDigitCode(w) Then Exit Function
    Else
        If w Like "*#*" Then Exit Function
        If afterMark And EcmLooksCode(w) Then Exit Function
    End If
    EcmKeepWord = w
End Function

' A number code rather than a name: 6 or more characters with 3 or more
' digits (ABA123456789, a bank's routing number) - not 7-ELEVEN or 1ST.
Private Function EcmDigitCode(ByVal w As String) As Boolean
    Dim i As Long, n As Long
    If Len(w) < 6 Then Exit Function
    For i = 1 To Len(w)
        If Mid$(w, i, 1) Like "#" Then n = n + 1
    Next i
    EcmDigitCode = (n >= 3)
End Function

' A letters-only reference code: 6 or more capitals with 5 consonants in a
' row, or hardly any vowels ("QXZKWPRTB") - not a word or name like
' "JOHNSMITH" or "COFFEE".
Private Function EcmLooksCode(ByVal w As String) As Boolean
    Dim i As Long, c As Long, streak As Long, most As Long, vowels As Long
    If Len(w) < 6 Then Exit Function
    For i = 1 To Len(w)
        c = AscW(Mid$(w, i, 1))
        If c < 65 Or c > 90 Then Exit Function
        If InStr(1, "AEIOUY", ChrW$(c), vbBinaryCompare) > 0 Then
            vowels = vowels + 1
            streak = 0
        Else
            streak = streak + 1
            If streak > most Then most = streak
        End If
    Next i
    EcmLooksCode = (most >= 5 Or vowels <= 0.15 * Len(w))
End Function

' For comparing merchants only: "AMAZON.COM" -> "AMAZON".
Private Function EcmNoDomain(ByVal w As String) As String
    Dim suffix As Variant
    For Each suffix In Array(".CO.UK", ".COM", ".NET", ".ORG", ".CO", ".IO", ".US")
        If Len(w) > Len(suffix) And UCase$(Right$(w, Len(suffix))) = suffix Then
            EcmNoDomain = Left$(w, Len(w) - Len(suffix))
            Exit Function
        End If
    Next suffix
    EcmNoDomain = w
End Function

' A counterparty's merchant: its name without codes (EcmStripCodes), upper
' case, punctuation, spaces and a web domain's ending removed -
' "AIRBNB * HMP94KJQ23" -> AIRBNB, "SAMS CLUB #4989" -> SAMSCLUB,
' "AMAZON.COM*MK12", "Amazon.com" and "Amazon.QXZKWPRTB" -> AMAZON.
Private Function EcmMerchantKey(ByVal cp As String) As String
    Dim w As Variant, k As String, cleaned As String, first As Boolean
    cleaned = UCase$(EcmCleanCpName(EcmStripCodes(cp)))
    first = True
    For Each w In Split(cleaned, " ")
        If first Or Not (w Like "*[0-9]*") Then k = k & Replace(EcmNoDomain(CStr(w)), "-", "")
        first = False
    Next w
    If k = "" Then k = Replace(Replace(cleaned, " ", ""), "-", "")
    EcmMerchantKey = Replace(k, ".", "")
End Function

' The name written for a merchant: the cleaned name without its codes
' ("THE HOME DEPOT #0816" -> THE HOME DEPOT, "Amazon.QXZKWPRTB" -> Amazon).
Private Function EcmMerchantName(ByVal cp As String) As String
    Dim w As Variant, out As String, cleaned As String, first As Boolean
    cleaned = EcmCleanCpName(EcmStripCodes(cp))
    first = True
    For Each w In Split(cleaned, " ")
        If (first Or Not (w Like "*[0-9]*")) And w <> "&" Then out = out & " " & w
        first = False
    Next w
    out = Trim$(out)
    If out = "" Then out = cleaned
    EcmMerchantName = out
End Function

' The ISO Code 2 for ECM's country - "US - United States", "USA - ...", "US"
' or "United States" - from Sheet1's country table (O37:O290 names, P ISO 2,
' Q ISO 3); "" when it isn't there.
Private Function CountryIso2(ByVal ws As Worksheet, ByVal v As String) As String
    Dim p As Long, code As String, rest As String, m As Variant
    v = Trim$(v)
    If v = "" Then Exit Function
    p = InStr(v, " - ")
    If p > 0 Then
        code = UCase$(Trim$(Left$(v, p - 1)))
        rest = Trim$(Mid$(v, p + 3))
    Else
        code = UCase$(v)
        rest = v
    End If
    m = CVErr(xlErrNA)
    If Len(code) = 2 Then
        m = Application.Match(code, ws.Range("P37:P290"), 0)
    ElseIf Len(code) = 3 Then
        m = Application.Match(code, ws.Range("Q37:Q290"), 0)
    End If
    If IsError(m) Then m = Application.Match(rest, ws.Range("O37:O290"), 0)
    If Not IsError(m) Then CountryIso2 = Trim$(CellStr(ws.Range("P37:P290").Cells(CLng(m), 1).Value))
End Function

' The Program_Library (A1:A97) entry for ECM's program text, or "" - tried as
' the ECM import tries it: the same name, one of the entry's other names (in
' brackets, or either side of a /), the longest name one starts with, then a
' shared distinctive word (word comes back as that word, to be checked).
Private Function MatchProgram(ByVal v As String, ByRef word As String) As String
    Dim lib As Range, c As Range, alts As Variant, a As Variant, nv As String, na As String
    Dim bestLen As Long, best As String, entry As String
    Dim vw As Variant, lw As Variant, nShared As Long, extra As Long, bestNShared As Long, bestExtra As Long
    Dim w As String, bestWord As String

    word = ""
    nv = ProgNorm(v)
    If nv = "" Then Exit Function
    On Error Resume Next
    Set lib = ThisWorkbook.Sheets("Program_Library").Range("A1:A97")
    On Error GoTo 0
    If lib Is Nothing Then Exit Function

    For Each c In lib.Cells                                   ' 1. the same name
        entry = CellStr(c.Value)
        If Trim$(entry) <> "" Then
            If ProgNorm(entry) = nv Then
                MatchProgram = entry
                Exit Function
            End If
        End If
    Next c
    For Each c In lib.Cells                                   ' 2. one of its other names
        entry = CellStr(c.Value)
        If Trim$(entry) <> "" Then
            For Each a In ProgAltNames(entry)
                If ProgNorm(CStr(a)) = nv Then
                    MatchProgram = entry
                    Exit Function
                End If
            Next a
        End If
    Next c
    For Each c In lib.Cells                                   ' 3. the longest name one starts with
        entry = CellStr(c.Value)
        If Trim$(entry) <> "" Then
            For Each a In ProgAltNames(entry)
                na = ProgNorm(CStr(a))
                If Len(na) >= 3 Then
                    If (nv & " ") Like (na & " *") Or (na & " ") Like (nv & " *") Then
                        If Len(na) > bestLen Then
                            bestLen = Len(na)
                            best = entry
                        End If
                    End If
                End If
            Next a
        End If
    Next c
    If best <> "" Then
        MatchProgram = best
        Exit Function
    End If

    bestExtra = 9999
    For Each c In lib.Cells                                   ' 4. a shared distinctive word
        entry = CellStr(c.Value)
        If Trim$(entry) <> "" Then
            nShared = 0
            extra = 0
            w = ""
            For Each lw In Split(ProgNorm(Replace(Replace(Replace(entry, "(", " "), ")", " "), "/", " ")), " ")
                If Not ProgGenericWord(CStr(lw)) Then
                    extra = extra + 1
                    For Each vw In Split(nv, " ")
                        If CStr(vw) = CStr(lw) Then
                            nShared = nShared + 1
                            extra = extra - 1
                            w = CStr(lw)
                            Exit For
                        End If
                    Next vw
                End If
            Next lw
            If nShared > 0 Then
                If nShared > bestNShared Or (nShared = bestNShared And extra < bestExtra) Then
                    bestNShared = nShared
                    bestExtra = extra
                    best = entry
                    bestWord = w
                End If
            End If
        End If
    Next c
    If best <> "" Then word = bestWord
    MatchProgram = best
End Function

' An entry's names to match on: all of it, the part outside brackets and the
' part inside, each split at "/".
Private Function ProgAltNames(ByVal full As String) As Variant
    Dim p As Long, q As Long, outside As String, inside As String
    p = InStr(full, "(")
    If p > 0 Then
        q = InStr(p, full, ")")
        If q = 0 Then q = Len(full) + 1
        outside = Left$(full, p - 1) & " " & Mid$(full, q + 1)
        inside = Mid$(full, p + 1, q - p - 1)
    Else
        outside = full
    End If
    ProgAltNames = Split(full & "|" & Replace(outside, "/", "|") & "|" & Replace(inside, "/", "|"), "|")
End Function

' Words too common in program names to match on.
Private Function ProgGenericWord(ByVal w As String) As Boolean
    If Len(w) < 3 Then
        ProgGenericWord = True
        Exit Function
    End If
    Select Case w
        Case "global", "money", "pay", "payment", "payments", "financial", "finance", "technology", "technologies", _
             "international", "bank", "banking", "transfer", "transfers", "remit", "remittance", "exchange", _
             "credit", "union", "card", "cards", "cash", "services", "service", "solutions", "solution", _
             "securities", "markets", "market", "cooperative", "platform", "digital", "network", "systems", _
             "group", "holdings", "company", "fintech", "trading", "capital", "usa", "europe", "evolution", "origination"
            ProgGenericWord = True
    End Select
End Function

' A program name for matching: lower case, letters and digits only, without
' company endings (Inc, Ltd, LLC...) or "the".
Private Function ProgNorm(ByVal s As String) As String
    Dim i As Long, ch As String, out As String, w As Variant, words As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then out = out & ch Else out = out & " "
    Next i
    For Each w In Split(Application.WorksheetFunction.Trim(out), " ")
        Select Case w
            Case "inc", "ltd", "llc", "corp", "corporation", "co", "pte", "limited", "plc", "gmbh", "sa", "ag", "bv", "lp", "llp", "the"
            Case Else
                If w <> "" Then words = words & " " & w
        End Select
    Next w
    ProgNorm = Trim$(words)
End Function

' The input cell (top-left of its merged block) that c belongs to, or Nothing
' when c is not one Ctrl+V pastes into.
Private Function PasteTarget(ByVal c As Range) As Range
    ' The input cells: Alert Related Information, the names and addresses, the
    ' OSDD inputs (not the Listed Entity tick boxes) and the country lookups.
    Const PASTE_CELLS As String = "J5:J10,J13:J14,J18:J22,T18:T22,W14:AB14,W18:AB22,G27,L27,T27"
    Dim t As Range
    Set t = c.MergeArea.Cells(1, 1)
    If Intersect(t, t.Worksheet.Range(PASTE_CELLS)) Is Nothing Then Exit Function
    If t.Locked = True Then Exit Function
    Set PasteTarget = t
End Function

' The next input cell down from cell in its column, past hidden rows; Nothing
' at the end of its block.
Private Function NextInputBelow(ByVal cell As Range) As Range
    Dim ws As Worksheet, r As Long
    Set ws = cell.Worksheet
    r = cell.MergeArea.Row + cell.MergeArea.Rows.Count
    Do While r <= 28
        If Not ws.Rows(r).Hidden Then
            Set NextInputBelow = PasteTarget(ws.Cells(r, cell.Column))
            Exit Function
        End If
        r = r + 1
    Loop
End Function

' One pasted value into cell, as text: a value starting = + - @ is kept as
' text rather than taken for a formula; blank clears the cell. A dropdown
' cell takes only one of its choices, spelt as the list spells it.
Private Sub PutPasted(ByVal cell As Range, ByVal s As String)
    If s = "" Then
        cell.Value = ""                  ' a blank copied cell clears it, as Excel's paste would
        Exit Sub
    End If
    If Not FitsList(cell, s) Then
        MsgBox """" & s & """ isn't one of the choices for this cell - pick it from the list.", _
            vbExclamation, "Paste"
        Exit Sub
    End If
    If cell.NumberFormat <> "@" And s Like "[=+@-]*" Then s = "'" & s
    cell.Value = s
End Sub

' Whether s may go in cell: always, unless the cell has a dropdown list, and
' then only one of its choices (s becomes the choice as the list spells it).
Private Function FitsList(ByVal cell As Range, ByRef s As String) As Boolean
    Dim vt As Long, f As String, items As Variant, v As Variant

    vt = -1
    On Error Resume Next
    vt = cell.Validation.Type
    On Error GoTo 0
    If vt <> xlValidateList Then
        FitsList = True
        Exit Function
    End If
    ' A list that lets other entries in (no error alert) - like the searchable
    ' country lookups - takes anything, as it would when typed.
    On Error Resume Next
    If Not cell.Validation.ShowError Then FitsList = True
    On Error GoTo 0
    If FitsList Then Exit Function
    f = cell.Validation.Formula1
    On Error Resume Next
    If Left$(f, 1) = "=" Then items = cell.Worksheet.Evaluate(Mid$(f, 2)) Else items = Split(f, ",")
    On Error GoTo 0
    If IsArray(items) Then
        For Each v In items
            If Not IsError(v) Then
                If StrComp(Trim$(CStr(v)), s, vbTextCompare) = 0 Then
                    s = Trim$(CStr(v))
                    FitsList = True
                    Exit Function
                End If
            End If
        Next v
    ElseIf Not IsError(items) And Not IsEmpty(items) Then
        If StrComp(Trim$(CStr(items)), s, vbTextCompare) = 0 Then
            s = Trim$(CStr(items))
            FitsList = True
        End If
    End If
End Function

' One pasted value as the text for cell: its lines joined with ", " - with
' "; " in Phone and Email (AA, AB), the way several are entered there.
Private Function CellText(ByVal v As String, ByVal cell As Range) As String
    CellText = JoinLines(PastedLines(v), IIf(cell.Column >= 27, "; ", ", "))
End Function

' Cells copied in Excel, as the clipboard's text holds them - cells split by
' tabs, rows by line breaks, and a cell with a line break or a quote in it
' in quotes, its quotes doubled - one value per row (a row's cells side by
' side, a cell's own line breaks kept). Blank rows stay, so a blank copied
' cell clears its cell as Excel's paste would; the line break Excel puts
' after the last row adds none.
Private Function ExcelCopyRows(ByVal txt As String) As Collection
    Dim out As New Collection, i As Long, n As Long, ch As String
    Dim cur As String, rowTxt As String, inQ As Boolean, atStart As Boolean

    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    n = Len(txt)
    atStart = True
    For i = 1 To n
        ch = Mid$(txt, i, 1)
        If inQ Then
            If ch = """" Then
                If i < n And Mid$(txt, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" And atStart Then
            inQ = True
            atStart = False
        ElseIf ch = vbTab Then
            rowTxt = rowTxt & cur & " "
            cur = ""
            atStart = True
        ElseIf ch = vbLf Then
            out.Add rowTxt & cur
            rowTxt = ""
            cur = ""
            atStart = True
        Else
            cur = cur & ch
            atStart = False
        End If
    Next i
    If cur <> "" Or rowTxt <> "" Then out.Add rowTxt & cur
    Set ExcelCopyRows = out
End Function

' The clipboard's text as lines: tabs and non-breaking spaces as spaces, runs
' of spaces as one, each line trimmed, blank lines left out.
Private Function PastedLines(ByVal txt As String) As Collection
    Dim out As New Collection, parts() As String, i As Long, t As String
    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    parts = Split(txt, vbLf)
    For i = LBound(parts) To UBound(parts)
        t = Replace(Replace(parts(i), vbTab, " "), Chr(160), " ")
        Do While InStr(t, "  ") > 0
            t = Replace(t, "  ", " ")
        Loop
        t = Trim$(t)
        If t <> "" Then out.Add t
    Next i
    Set PastedLines = out
End Function

Private Function JoinLines(ByVal lines As Collection, ByVal sep As String) As String
    Dim item As Variant
    For Each item In lines
        JoinLines = JoinLines & IIf(JoinLines = "", "", sep) & item
    Next item
End Function

' The clipboard's text ("" when it holds none, or can't be opened).
Private Function ClipboardText() As String
    Dim h As LongPtr, p As LongPtr, n As Long, s As String, k As Long
    If IsClipboardFormatAvailable(13) = 0 Then Exit Function        ' 13 = CF_UNICODETEXT
    For k = 1 To 5
        If OpenClipboard(0) <> 0 Then Exit For
        DoEvents
    Next k
    If k > 5 Then Exit Function
    h = GetClipboardData(13)
    If h <> 0 Then
        p = GlobalLock(h)
        If p <> 0 Then
            n = lstrlenW(p)
            If n > 0 Then
                s = String$(n, 0)
                MoveMemory StrPtr(s), p, n * 2
            End If
            GlobalUnlock h
        End If
    End If
    CloseClipboard
    ClipboardText = s
End Function

' Puts s on the clipboard as text.
Private Sub PutClipboardText(ByVal s As String)
    Dim h As LongPtr, p As LongPtr, bytes As Long
    If Len(s) = 0 Then Exit Sub
    bytes = (Len(s) + 1) * 2
    h = GlobalAlloc(2, bytes)                                       ' 2 = GMEM_MOVEABLE
    If h = 0 Then Exit Sub
    p = GlobalLock(h)
    If p = 0 Then
        GlobalFree h
        Exit Sub
    End If
    MoveMemory p, StrPtr(s), bytes
    GlobalUnlock h
    If OpenClipboard(0) = 0 Then
        GlobalFree h
        Exit Sub
    End If
    EmptyClipboard
    If SetClipboardData(13, h) = 0 Then GlobalFree h
    CloseClipboard
End Sub

'==================================================================
' PDF Merge for every entity at once (v4.12)
'
' Once Backend_Settings B5 holds the Run URL of the "OSDD Merge All"
' Power Automate Desktop flow (PAD_OSDD_Merge_All.txt; Alt+F8
' PdfMergeAllSetup puts it there), the PDF Merge button - Module10's
' Trigger_PAD_Merge_Flow, which asks PdfMergeAllStart first - merges the
' customer's and every counterparty's search PDFs in one go. Each goes
' into the case folder under the name the one-entity merge gives it,
' <ECM>_<Alert>_<customer name>_MergedOSDD.pdf or
' <ECM>_<Alert>_CP<k>_<name>_MergedOSDD.pdf, so merging again replaces
' it. With B5 empty the button asks for one entity, as before; Alt+F8
' PdfMergeOneEntity always does.
'
' The choosing is done here and the flow only merges. Each entity's
' search PDFs for this case and alert ("<ECM>_<Alert>_CP1_<n>_...") in
' the case's OSDD Searches folder, in search-number order and without
' the flagged copies, are copied as 001.pdf, 002.pdf... into a folder of
' their own under %LOCALAPPDATA%\OsddMergeAll, with a job file beside it
' holding three lines: the entity's line for the flow's closing message,
' the merged PDF's path and that folder. The flow merges each job, then
' deletes the copies and the job file. An entity with a single PDF has it
' copied straight to its merged name. Only counts are logged.
'==================================================================

' The PDF Merge button asks this first. True when it has dealt with the
' click - started the flow, or said why it couldn't; False to let the
' button ask for one entity, as before (B5 empty, or PdfMergeOneEntity).
Public Function PdfMergeAllStart() As Boolean
    Dim url As String, ws As Worksheet, FSO As Object, fl As Object, picked As Collection
    Dim ecmRaw As String, alertRaw As String, caseDir As String, srcDir As String, root As String
    Dim base As String, tags(1 To 6) As String, outNames(1 To 6) As String, nEnt As Long
    Dim pdfNames As New Collection, r As Long, i As Long, k As Long, jobDir As String, msg As String
    Dim nFlagged As Long, total As Long, totalFlagged As Long, mergedPath As String, errNum As Long

    If m_mergeOneEntity Then
        m_mergeOneEntity = False
        Exit Function
    End If
    On Error Resume Next
    url = Trim$(CStr(ThisWorkbook.Sheets("Backend_Settings").Range(MERGE_ALL_URL_CELL).Value))
    Set ws = ThisWorkbook.Sheets("Sheet1")
    On Error GoTo 0
    If url = "" Or ws Is Nothing Then Exit Function
    PdfMergeAllStart = True
    If LCase$(Left$(url, 17)) <> "ms-powerautomate:" Then
        MsgBox "Backend_Settings " & MERGE_ALL_URL_CELL & " doesn't hold a Power Automate Run URL " & _
            "(one starts ms-powerautomate:). Alt+F8 PdfMergeAllSetup puts the right one there.", _
            vbExclamation, "PDF Merge"
        Exit Function
    End If
    On Error GoTo Fail

    ' Every entity named on Sheet1, with the part of its merged PDF's name
    ' the one-entity merge takes (Module10: the name, or CP<k>_<name>).
    If Trim$(CStr(ws.Range("J13").Value)) <> "" Then
        nEnt = 1
        tags(1) = "Customer"
        outNames(1) = Trim$(CStr(ws.Range("J13").Value))
    End If
    For r = CP_FIRST_ROW To CP_LAST_ROW
        If Trim$(CStr(ws.Range("J" & r).Value)) <> "" Then
            nEnt = nEnt + 1
            tags(nEnt) = "CP" & (r - CP_FIRST_ROW + 1)
            outNames(nEnt) = tags(nEnt) & "_" & Trim$(CStr(ws.Range("J" & r).Value))
        End If
    Next r
    ecmRaw = Trim$(CStr(ws.Range("J9").Value))
    alertRaw = Trim$(CStr(ws.Range("J10").Value))
    If ecmRaw = "" Or nEnt = 0 Then
        MsgBox IIf(ecmRaw = "", "There's no ECM Case ID in J9 - the case folder is found by it.", _
            "There's no customer or counterparty name on Sheet1 to merge PDFs for."), vbExclamation, "PDF Merge"
        Exit Function
    End If

    ' The case folder the search saved to, and the start its files' names share.
    caseDir = OsddCaseFolder(SanitizeFileNamePart(ecmRaw))
    If caseDir = "" Then caseDir = PickOsddCaseFolder()
    If caseDir = "" Then Exit Function
    srcDir = caseDir & "\OSDD Searches"
    base = OsddBaseName(SanitizeFileNamePart(ecmRaw), SanitizeFileNamePart(alertRaw))
    Set FSO = CreateObject("Scripting.FileSystemObject")
    For Each fl In FSO.GetFolder(srcDir).Files
        pdfNames.Add CStr(fl.Name)
    Next fl

    ' A clean working folder: whatever an earlier click left goes first.
    root = Environ$("LOCALAPPDATA") & "\OsddMergeAll"
    If FSO.FolderExists(root) Then
        On Error Resume Next
        FSO.DeleteFolder root, True
        On Error GoTo Fail
        If FSO.FolderExists(root) Then
            MsgBox "The last merge's copies couldn't be cleared - is the OSDD Merge All flow still " & _
                "running? Let it finish, then click PDF Merge again.", vbExclamation, "PDF Merge"
            Exit Function
        End If
    End If
    FSO.CreateFolder root

    For i = 1 To nEnt
        nFlagged = 0
        Set picked = MergeAllPick(pdfNames, base & "_" & tags(i) & "_", nFlagged)
        jobDir = root & "\" & i & "_" & tags(i)
        FSO.CreateFolder jobDir
        mergedPath = caseDir & "\" & MergeNamePart(ecmRaw) & "_" & MergeNamePart(alertRaw) & "_" & _
            MergeNamePart(outNames(i)) & "_MergedOSDD.pdf"
        If picked.Count = 1 Then
            ' One PDF is its own merged PDF: copied here, the flow only reports it.
            On Error Resume Next
            FSO.CopyFile srcDir & "\" & picked(1), mergedPath, True
            errNum = Err.Number
            On Error GoTo Fail
            If errNum <> 0 Then
                MsgBox tags(i) & "'s merged PDF couldn't be written - is it open? Close it and click " & _
                    "PDF Merge again.", vbExclamation, "PDF Merge"
                Exit Function
            End If
        Else
            For k = 1 To picked.Count
                FSO.CopyFile srcDir & "\" & picked(k), jobDir & "\" & Format$(k, "000") & ".pdf", True
            Next k
        End If
        If picked.Count = 0 Then
            msg = tags(i) & ": no search PDFs for this case and alert"
        Else
            msg = tags(i) & ": " & picked.Count & IIf(picked.Count = 1, " PDF", " PDFs")
        End If
        If nFlagged > 0 Then msg = msg & ", " & nFlagged & " flagged left out"
        MergeAllWriteJob root & "\" & i & "_" & tags(i) & ".txt", msg & vbCrLf & mergedPath & vbCrLf & jobDir
        total = total + picked.Count
        totalFlagged = totalFlagged + nFlagged
    Next i
    If total = 0 Then
        On Error Resume Next
        FSO.DeleteFolder root, True
        On Error GoTo 0
        If totalFlagged > 0 Then
            msg = "The only search PDFs for this case and alert are flagged ones (" & totalFlagged & _
                ") - nothing to merge. Alt+F8 PdfMergeOneEntity merges files you pick."
        Else
            msg = "There are no search PDFs for this case and alert in its OSDD Searches folder - " & _
                "nothing to merge."
        End If
        MsgBox msg, vbExclamation, "PDF Merge"
        Exit Function
    End If

    LogStep "MERGE ALL: " & nEnt & " entities, " & total & " PDFs, " & totalFlagged & _
        " flagged left out - starting the flow"
    On Error Resume Next
    CreateObject("Shell.Application").ShellExecute url
    If Err.Number <> 0 Then
        Err.Clear
        ThisWorkbook.FollowHyperlink Address:=url
    End If
    If Err.Number <> 0 Then
        MsgBox "Power Automate couldn't be started (" & Err.Description & "). Check the Run URL in " & _
            "Backend_Settings " & MERGE_ALL_URL_CELL & " (Alt+F8 PdfMergeAllSetup).", vbExclamation, "PDF Merge"
    End If
    On Error GoTo 0
    Exit Function
Fail:
    MsgBox "PDF Merge stopped: error " & Err.Number & ": " & Err.Description, vbExclamation, "PDF Merge"
End Function

' Alt+F8, once: puts the OSDD Merge All flow's Run URL in Backend_Settings
' B5 (PAD_OSDD_Merge_All.txt says where Power Automate shows it). Empty
' turns the one-click merge off again.
Public Sub PdfMergeAllSetup()
    Dim ws As Worksheet, v As Variant, url As String, wasProt As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Backend_Settings")
    On Error GoTo Fail
    If ws Is Nothing Then
        MsgBox "This workbook has no Backend_Settings sheet.", vbExclamation, "PDF Merge"
        Exit Sub
    End If
    v = Application.InputBox("Paste the Run URL of the OSDD Merge All flow (Power Automate: the " & _
        "flow's Properties > Details > Run URL)." & vbCrLf & vbCrLf & _
        "Leave it empty to merge one entity at a time again.", "PDF Merge for every entity", _
        Trim$(CStr(ws.Range(MERGE_ALL_URL_CELL).Value)), Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub                   ' Cancel
    url = Trim$(CStr(v))
    If url <> "" And LCase$(Left$(url, 17)) <> "ms-powerautomate:" Then
        MsgBox "That isn't a Run URL - one starts ms-powerautomate:. Nothing was changed.", _
            vbExclamation, "PDF Merge"
        Exit Sub
    End If
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect Password:="p7ss"
    If Trim$(CStr(ws.Range("A5").Value)) = "" Then ws.Range("A5").Value = "Flow_MergeAll"
    ws.Range(MERGE_ALL_URL_CELL).Value = url
    If wasProt Then ws.Protect Password:="p7ss"
    MsgBox IIf(url = "", "One-click merge is off: PDF Merge asks for one entity, as before.", _
        "Saved. PDF Merge now merges every entity in one go. Stop the Merge Watcher flow first " & _
        "if it is running - Power Automate runs one flow at a time."), vbInformation, "PDF Merge"
    Exit Sub
Fail:
    MsgBox "Backend_Settings couldn't be changed (" & Err.Description & "). Put the Run URL in its " & _
        "cell " & MERGE_ALL_URL_CELL & " by hand.", vbExclamation, "PDF Merge"
End Sub

' Alt+F8: the one-entity PDF Merge - pick the entity, then the PDFs - even
' with the Run URL in B5, e.g. to put a flagged page in by hand.
Public Sub PdfMergeOneEntity()
    m_mergeOneEntity = True
    On Error Resume Next
    Application.Run "'" & ThisWorkbook.Name & "'!Trigger_PAD_Merge_Flow"
    If Err.Number <> 0 Then MsgBox "PDF Merge didn't run: " & Err.Description, vbExclamation, "PDF Merge"
    On Error GoTo 0
    m_mergeOneEntity = False
End Sub

' "<ECM>_<Alert>" as every search file's name starts: the two parts as
' SanitizeFileNamePart leaves them, spaces as "_", no "__", and no "_" at
' either end.
Private Function OsddBaseName(ByVal ecmPart As String, ByVal alertPart As String) As String
    Dim s As String
    s = Replace(ecmPart & "_" & alertPart, " ", "_")
    Do While InStr(s, "__") > 0
        s = Replace(s, "__", "_")
    Loop
    Do While Len(s) > 0 And Right$(s, 1) = "_"
        s = Left$(s, Len(s) - 1)
    Loop
    Do While Len(s) > 0 And Left$(s, 1) = "_"
        s = Mid$(s, 2)
    Loop
    OsddBaseName = s
End Function

' The search PDFs among fileNames that are one entity's for this case and
' alert - prefix ("<ECM>_<Alert>_CP1_"), the search number, "_" - in number
' order (highest first while MERGE_ALL_HIGHEST_FIRST), without the flagged
' copies. nFlagged counts the flagged searches with no unflagged file.
Private Function MergeAllPick(ByVal fileNames As Collection, ByVal prefix As String, _
    ByRef nFlagged As Long) As Collection
    Dim nm As Variant, s As String, rest As String, p As Long, num As Long, i As Long, j As Long
    Dim keepNum() As Long, keepName() As String, nKeep As Long, flagNum() As Long, nFlag As Long
    Dim t As Long, ts As String, goesFirst As Boolean, dup As Boolean, picked As New Collection

    ReDim keepNum(1 To fileNames.Count + 1)
    ReDim keepName(1 To fileNames.Count + 1)
    ReDim flagNum(1 To fileNames.Count + 1)
    For Each nm In fileNames
        s = CStr(nm)
        If StrComp(Left$(s, Len(prefix)), prefix, vbTextCompare) = 0 And LCase$(Right$(s, 4)) = ".pdf" Then
            rest = Mid$(s, Len(prefix) + 1)
            p = InStr(rest, "_")
            If p > 1 And p < 7 Then
                If Not (Left$(rest, p - 1) Like "*[!0-9]*") Then
                    num = CLng(Left$(rest, p - 1))
                    If InStr(1, s, CAPTCHA_FLAG_SUFFIX, vbTextCompare) > 0 Or _
                        InStr(1, s, CONSENT_FLAG_SUFFIX, vbTextCompare) > 0 Then
                        nFlag = nFlag + 1
                        flagNum(nFlag) = num
                    Else
                        nKeep = nKeep + 1
                        keepNum(nKeep) = num
                        keepName(nKeep) = s
                    End If
                End If
            End If
        End If
    Next nm

    ' A flagged copy counts only when its search has no good file (an
    ' earlier run's leftover doesn't), and once.
    For i = 1 To nFlag
        dup = False
        For j = 1 To nKeep
            If keepNum(j) = flagNum(i) Then dup = True
        Next j
        For j = 1 To i - 1
            If flagNum(j) = flagNum(i) Then dup = True
        Next j
        If Not dup Then nFlagged = nFlagged + 1
    Next i

    ' Search-number order, as numbers (10 after 9); the name settles a tie.
    For i = 2 To nKeep
        t = keepNum(i)
        ts = keepName(i)
        j = i - 1
        Do While j >= 1
            If keepNum(j) = t Then
                goesFirst = (StrComp(ts, keepName(j), vbTextCompare) < 0)
            ElseIf MERGE_ALL_HIGHEST_FIRST Then
                goesFirst = (t > keepNum(j))
            Else
                goesFirst = (t < keepNum(j))
            End If
            If Not goesFirst Then Exit Do
            keepNum(j + 1) = keepNum(j)
            keepName(j + 1) = keepName(j)
            j = j - 1
        Loop
        keepNum(j + 1) = t
        keepName(j + 1) = ts
    Next i
    For i = 1 To nKeep
        picked.Add keepName(i)
    Next i
    Set MergeAllPick = picked
End Function

' A part of a merged PDF's name as the one-entity merge writes it: line
' breaks as spaces (Module10), ": " as "_" (the flow's ":\s" rule), and
' anything else a file name can't hold as "_" (the one-entity merge
' stopped on those).
Private Function MergeNamePart(ByVal s As String) As String
    Dim i As Long, c As Long, out As String
    s = Replace(Replace(Replace(Trim$(s), vbCrLf, " "), vbLf, " "), vbCr, " ")
    s = Replace(Replace(Replace(s, ": ", "_"), ":" & vbTab, "_"), ":" & ChrW$(160), "_")
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Or InStr("\/:*?""<>|", Mid$(s, i, 1)) > 0 Then
            out = out & "_"
        Else
            out = out & Mid$(s, i, 1)
        End If
    Next i
    MergeNamePart = out
End Function

' The case folder <Desktop>\<ECM> holding OSDD Searches, on whichever
' Desktop this PC's search saved to: OneDrive's (the search's first
' choice), the one Windows reports, or the profile's own. "" when none
' has it.
Private Function OsddCaseFolder(ByVal ecmName As String) As String
    Dim FSO As Object, cands As New Collection, p As Variant, d As String, prof As String
    If ecmName = "" Then Exit Function
    Set FSO = CreateObject("Scripting.FileSystemObject")
    prof = Environ$("USERPROFILE")
    On Error Resume Next
    cands.Add Environ$("OneDriveCommercial") & "\Desktop"
    d = Dir$(prof & "\OneDrive*", vbDirectory)
    Do While d <> ""
        cands.Add prof & "\" & d & "\Desktop"
        d = Dir$()
    Loop
    cands.Add Environ$("OneDrive") & "\Desktop"
    cands.Add CStr(CreateObject("WScript.Shell").SpecialFolders("Desktop"))
    cands.Add prof & "\Desktop"
    On Error GoTo 0
    For Each p In cands
        If Len(p) > 9 Then
            If FSO.FolderExists(p & "\" & ecmName & "\OSDD Searches") Then
                OsddCaseFolder = p & "\" & ecmName
                Exit Function
            End If
        End If
    Next p
End Function

' The case folder picked by hand when it isn't on a Desktop: the folder
' holding OSDD Searches (OSDD Searches itself will do). "" when cancelled.
Private Function PickOsddCaseFolder() As String
    Dim p As String
    With Application.FileDialog(4)                    ' msoFileDialogFolderPicker
        .Title = "PDF Merge - the case folder (the one holding OSDD Searches)"
        If .Show <> -1 Then Exit Function
        p = .SelectedItems(1)
    End With
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If StrComp(Mid$(p, InStrRev(p, "\") + 1), "OSDD Searches", vbTextCompare) = 0 Then
        p = Left$(p, InStrRev(p, "\") - 1)
    End If
    If CreateObject("Scripting.FileSystemObject").FolderExists(p & "\OSDD Searches") Then
        PickOsddCaseFolder = p
    Else
        MsgBox "That folder has no OSDD Searches folder in it.", vbExclamation, "PDF Merge"
    End If
End Function

' A job file for the flow, UTF-8 without the byte-order mark - nothing
' hidden in front of its first line.
Private Sub MergeAllWriteJob(ByVal path As String, ByVal body As String)
    Dim txt As Object, outStream As Object
    Set txt = CreateObject("ADODB.Stream")
    txt.Type = 2
    txt.Charset = "utf-8"
    txt.Open
    txt.WriteText body
    txt.Position = 0
    txt.Type = 1                                      ' bytes, past the 3-byte mark
    txt.Position = 3
    Set outStream = CreateObject("ADODB.Stream")
    outStream.Type = 1
    outStream.Open
    txt.CopyTo outStream
    outStream.SaveToFile path, 2                      ' overwrite
    outStream.Close
    txt.Close
End Sub
