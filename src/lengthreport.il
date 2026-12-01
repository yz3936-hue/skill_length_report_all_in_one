; LengthReport v0.21 - internal ASCII spaces filename test.
; Target: Allegro 17.4-2019 S037. ASCII source, no Excel COM.
; UI object names are based on length_test.scr and ength_test_B.scr.
; Change only this installation path, then load this file again.
llexport_home = "C:/Cadence/LengthReport_v21"
LRActive = nil
LRSerial = 0
LRWorksheets = list(
  list("Min/Max Propagation Delays" "Min/Max_Propagation_Delays" 28 "01_MinMax.html")
  list("Total Etch Length" "Total_Etch_Length" 29 "02_TotalEtch.html")
  list("Differential Pair" "Differential_Pair" 34 "03_DifferentialPair.html")
  list("Relative Propagation Delay" "Relative_Propagation_Delay" 30 "04_RelativeDelay.html")
)

procedure(LRSlash(path)
  let((result ch)
    result = ""
    for(i 1 strlen(path)
      ch = substring(path i 1)
      result = strcat(result if(ch == "\\" then "/" else ch))
    )
    result
  )
)

procedure(LRStatus(job state detail)
  let((port)
    port = outfile(strcat(job "/replay.status") "w")
    when(port fprintf(port "%s\n%s\n" state detail) close(port))
  )
)

procedure(LRFail(message)
  let((notifier command)
    axlMsgPut(message)
    notifier = strcat(llexport_home "/Notify-LengthReport.ps1")
    when(isFile(notifier)
      command = sprintf(nil "cmd /c start \"Length Report\" powershell.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File \"%s\" -Failure -Message \"%s\"" notifier message)
      system(command)
    )
    nil
  )
)

procedure(LRWriteReplay(path boardName htmlFolder token)
  prog((port title key number view frozen host target rootId ch)
    port = outfile(path "w")
    unless(port return(nil))
    fprintf(port "# LengthReport v0.21: generated from recorded CM QtSignal events.\n")
    fprintf(port "version 17.4\nsetwindow pcb\ncmgr\n")
    fprintf(port "QtSignal m_domainSelector WS_Electrical itemSelectionChanged\n")
    fprintf(port "QtSignal m_dockWsQtWidgetContents m_domainSelector currentChanged\n")
    fprintf(port "QtSignal m_dockWsQtWidgetContents m_domainSelector currentChanged Electrical\n")
    ; Recorded 17.4 context row key: uppercase, one underscore per space.
    rootId = ""
    for(i 1 strlen(boardName)
      ch = substring(boardName i 1)
      rootId = strcat(rootId if(ch == " " then "_" else upperCase(ch)))
    )
    foreach(item LRWorksheets
      title = car(item)
      key = cadr(item)
      number = caddr(item)
      view = sprintf(nil "%s_WorksheetView%d" key number)
      frozen = strcat("Frozen_" view)
      host = sprintf(nil "CCMViewHost%d" number)
      target = strcat(htmlFolder "/" cadddr(item))
      fprintf(port "# Worksheet: %s\n" title)
      fprintf(port "QtSignal m_domainSelector WS_Electrical itemSelectionChanged Net Routing \"%s\"\n" title)
      fprintf(port "QtSignal m_domainSelector WS_Electrical itemClicked Net Routing \"%s\"\n" title)
      ; Manual recording had expanded rows before Analyze. Expand before selecting root.
      fprintf(port "QtSignal m_menuBar menuView Triggered \"Expand All Rows\"\n")
      ; V16 test retained: one current-item event per worksheet, not completion proof.
      fprintf(port "QtSignal %s tableWidget currentChanged \"%s\"\n" host boardName)
      ; Root row context: exact pattern recorded on views 29, 30 and 34.
      ; View 28 is observed in the first recording; the same pattern is adapted.
      fprintf(port "QtSignal %s %s MBR \"(%s,NAME)\" +\n" host view rootId)
      fprintf(port "QtSignal \"(3,2,0,0)\"\n")
      fprintf(port "QtSignal %s %s ContextMenu +\n" view frozen)
      fprintf(port "QtSignal \"(%s,NAME)\"\n" rootId)
      ; One Analyze event per worksheet, promoted from the V13 single-event test.
      fprintf(port "QtSignal superMenu RMBMenu Triggered Analyze\n")
      fprintf(port "QtSignal m_menuBar menuView Triggered \"Expand All Rows\"\n")
      ; Never replay thousands of board-specific group/net expansion events.
      fprintf(port "QtSignal menuFile menuExport Triggered \"HTML File...\"\n")
      fprintf(port "QtSignal File AQFileDialog finished 1\n")
      fprintf(port "QtFillin \"%s\"\n" target)
      fprintf(port "QtSignal m_menuBar menuFile Triggered \"HTML File...\"\n")
      fprintf(port "QtSignal MainWindow ReportViewerDlg closed\n")
    )
    fprintf(port "setwindow cmgr\ncm exit\nsetwindow pcb\n")
    ; Runs only when the replay interpreter reaches the final command.
    ; This marker is NOT an independent CM analysis-completion signal.
    fprintf(port "skill LRReplayFinished(%d)\n" token)
    close(port)
    return(t)
  )
)

procedure(LRReplayFinished(token)
  prog((request job htmlFolder board boardName publisher command missing port)
    request = LRActive
    unless(request && token == car(request) return(nil))
    job = cadr(request)
    board = caddr(request)
    boardName = cadddr(request)
    htmlFolder = strcat(job "/html")
    unless(stringp(axlGetDrawingName()) && LRSlash(axlGetDrawingName()) == board
      LRStatus(job "failed" "Active BRD changed during replay; Excel conversion was not started.")
      LRActive = nil
      LRFail("LengthReport: active BRD changed. Export stopped.")
      return(nil)
    )
    missing = nil
    foreach(item LRWorksheets
      unless(isFile(strcat(htmlFolder "/" cadddr(item))) missing = t)
    )
    when(missing
      LRStatus(job "failed" "Replay returned without all four HTML files. See generated replay.scr and Allegro Command.")
      LRActive = nil
      LRFail("LengthReport: one or more CM HTML exports are missing. No Excel was generated.")
      printf("LengthReport diagnostics: %s\n" job)
      return(nil)
    )
    port = outfile(strcat(job "/replay.finished") "w")
    unless(port
      LRStatus(job "failed" "Cannot write replay marker.")
      LRActive = nil
      LRFail("LengthReport: cannot write replay marker. Excel was not created.")
      return(nil)
    )
    fprintf(port "%d\n" token)
    close(port)
    LRStatus(job "replay-reached-end" "Four HTML files exist. Publisher will validate worksheet identity and contents; independent Analyze completion remains unverified.")
    publisher = strcat(llexport_home "/Publish-LengthReport.ps1")
    command = sprintf(nil "cmd /c start \"Length Report\" powershell.exe -NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File \"%s\" -JobDirectory \"%s\"" publisher job)
    LRActive = nil
    system(command)
    axlMsgPut("LengthReport: CM replay reached the end. Excel conversion started; see publish.status.")
    printf("LengthReport output folder: %s\n" job)
    return(t)
  )
)

procedure(LRRoutingSnapshot()
  prog((design nets branches total disconnected paths net branch child)
    design = axlDBGetDesign()
    unless(design return(nil))
    nets = design->nets
    unless(nets return(nil))
    total = 0 disconnected = 0 paths = 0
    foreach(net nets
      total = total+1
      branches = net->branches
      ; Count physical connectivity branches, including nets hidden by NO_RAT.
      when(length(branches) > 1 disconnected = disconnected+1)
      foreach(branch branches
        foreach(child branch->children
          when(child->objType == "path" paths = paths+1)
        )
      )
    )
    return(list(total disconnected paths))
  )
)

procedure(llexport()
  prog((board folder boardName cut root job htmlFolder script port command posted n valid ch snapshot stats routingState decision)
    when(LRActive
      LRFail("LengthReport: a replay is pending. Use llreset only if that replay has stopped.")
      return(nil)
    )
    foreach(name '("Publish-LengthReport.ps1" "Convert-LengthReport.ps1" "lengthreport_xlsx.ps1" "LengthReport-Files.ps1" "Notify-LengthReport.ps1" "LengthReport-Fast.cs" "Progress-LengthReport.ps1" "LengthReport-Routing.ps1")
      unless(isFile(strcat(llexport_home "/" name))
        printf("LengthReport: missing %s/%s. Install the whole package.\n" llexport_home name)
        LRFail("LengthReport: required tool files are missing. Install the whole package.")
        return(nil)
      )
    )
    board = axlGetDrawingName()
    unless(stringp(board) && strlen(board) > 4
      LRFail("LengthReport: open a saved BRD first.") return(nil)
    )
    board = LRSlash(board)
    unless(isFile(board) && lowerCase(substring(board strlen(board)-3)) == ".brd"
      LRFail("LengthReport: save the drawing as a BRD first.") return(nil)
    )
    foreach(path list(board llexport_home)
      when(index(path "%") || index(path "!") || index(path "\"") || index(path "\n") || index(path "\r")
        LRFail("LR_INVALID_PATH") return(nil)
      )
    )
    cut = 0
    for(i 1 strlen(board) when(substring(board i 1) == "/" cut = i))
    unless(cut > 0 LRFail("LengthReport: cannot resolve full BRD path.") return(nil))
    folder = substring(board 1 cut)
    boardName = substring(board cut+1 strlen(board)-cut-4)
    ; Recorded CM root IDs match the filename stem for the supplied design.
    ; Allow internal ASCII spacess; preserve names verbatim.
    valid = strlen(boardName) > 0
    for(i 1 strlen(boardName)
      ch = substring(boardName i 1)
      unless(index("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_- " ch) valid = nil)
    )
    when(strlen(boardName) > 0
      when(substring(boardName 1 1) == " " || substring(boardName strlen(boardName) 1) == " "
        valid = nil
      )
    )
    unless(valid
      LRFail("LR_INVALID_BOARD_NAME")
      return(nil)
    )
    root = strcat(folder "length_work")
    unless(isDir(root) unless(createDir(root) LRFail("LengthReport: cannot create output folder.") return(nil)))
    n = 1
    job = sprintf(nil "%s/run_%03d" root n)
    while(isDir(job) || isFile(job) n = n+1 job = sprintf(nil "%s/run_%03d" root n))
    unless(createDir(job) LRFail("LengthReport: cannot create a new run folder.") return(nil))
    htmlFolder = strcat(job "/html")
    unless(createDir(htmlFolder) LRFail("LengthReport: cannot create HTML folder.") return(nil))
    LRSerial = LRSerial+1
    port = outfile(strcat(job "/request.txt") "w")
    unless(port LRFail("LengthReport: cannot write export request.") return(nil))
    fprintf(port "%s\n%s\n%d\n" board boardName LRSerial)
    close(port)
    ; Read-only snapshot before CM replay. Failure is UNKNOWN, never complete.
    stats = nil
    snapshot = errset(LRRoutingSnapshot() t)
    when(snapshot stats = car(snapshot))
    routingState = "unknown"
    when(stats
      routingState = "no-disconnected"
      when(cadr(stats) > 0
        routingState = "incomplete"
        when(caddr(stats) == 0 routingState = "no-path")
      )
    )
    port = outfile(strcat(job "/routing_state.txt") "w")
    unless(port LRFail("LengthReport: cannot write routing snapshot.") return(nil))
    fprintf(port "LRROUTING1\n%s\n%s\n" boardName routingState)
    if(stats then
      fprintf(port "%d\n%d\n%d\n" car(stats) cadr(stats) caddr(stats))
    else
      fprintf(port "-1\n-1\n-1\n")
    )
    close(port)
    ; Synchronous standard Windows question. No CAD edits, routing or DRC changes.
    command = sprintf(nil "powershell.exe -NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File \"%s/LengthReport-Routing.ps1\" -RoutingDirectory \"%s\" -RunRoutingPreflight" llexport_home job)
    system(command)
    decision = nil
    port = infile(strcat(job "/routing_decision.txt"))
    when(port gets(decision port) close(port))
    unless(decision
      LRStatus(job "failed" "Routing preflight did not return a decision. No CM replay was started.")
      LRFail("LengthReport: routing warning could not be completed. Export stopped; see the new run folder.")
      return(nil)
    )
    unless(decision && rexMatchp("^continue" decision)
      LRStatus(job "cancelled" "Routing warning was cancelled or no approval was received. No CM replay was started.")
      axlMsgPut("LengthReport: export cancelled before Analyze; see routing_state.txt.")
      return(nil)
    )
    script = strcat(job "/replay.scr")
    unless(LRWriteReplay(script boardName htmlFolder LRSerial)
      LRFail("LengthReport: cannot write CM replay script.") return(nil)
    )
    LRActive = list(LRSerial job board boardName)
    LRStatus(job "queued" "Native CM replay queued; no independent analysis-completion signal is available in these recordings.")
    ; Independent non-modal observer. Closing it never cancels replay/publication.
    command = sprintf(nil "cmd /c start \"Length Progress\" powershell.exe -NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File \"%s/Progress-LengthReport.ps1\" -JobDirectory \"%s\"" llexport_home job)
    system(command)
    command = sprintf(nil "replay \"%s\"" script)
    posted = errset(axlShellPost(command) t)
    unless(posted
      LRStatus(job "failed" "Could not post the native replay command.")
      LRActive = nil
      LRFail("LengthReport: could not start the native CM replay.")
      return(nil)
    )
    printf("LengthReport V17: routing preflight passed; four current-item events; one Analyze per page.\n")
    printf("LengthReport job: %s\n" job)
    return(t)
  )
)

procedure(llreset()
  when(LRActive
    LRStatus(cadr(LRActive) "abandoned" "User reset the pending replay state. No conversion was approved by this reset.")
    LRActive = nil
  )
  axlMsgPut("LengthReport pending state cleared. This does not cancel an executing replay.")
)

axlCmdRegister("llexport" 'llexport ?cmdType "general")
axlCmdRegister("llreset" 'llreset ?cmdType "general")
printf("LengthReport V17 TEST loaded. Command: llexport. Routing warnings + four current-item events.\n")
