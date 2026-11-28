Attribute VB_Name = "ContractPrompt"
Option Explicit

' ============================================================
'  Export contract + comments as an AI-ready Markdown prompt
'  Run: ExportContractPrompt
' ============================================================

Private Const INCLUDE_RESOLVED As Boolean = True   ' False = skip resolved comments
Private Const MAX_HEADING As Long = 6

Private gLang As String            ' "fa" or "en"
Private gCnt As Long
Private gStart() As Long
Private gEnd() As Long
Private gNum() As Long
Private gValid() As Boolean
Private gText() As String
Private gAuthor() As String

Public Sub ExportContractPrompt()
    Dim oDoc As Document, nDoc As Document
    Dim extra As String, outTxt As String, n As Long
    Dim oldScreenUpdating As Boolean

    oldScreenUpdating = Application.ScreenUpdating
    On Error GoTo Fail
    Set oDoc = ActiveDocument
    If oDoc.Comments.Count = 0 Then
        MsgBox "No comments found in this document.", vbInformation
        Exit Sub
    End If

    gLang = DetectLanguage(oDoc)
    n = LoadComments(oDoc)
    If n = 0 Then
        MsgBox "No usable comments found.", vbInformation
        Exit Sub
    End If

    ' NOTE: MsgBox/InputBox cannot show Persian on many systems, so dialogs are English only.
    If MsgBox("Add an empty 'Additional instructions' section to the output" & vbCr & _
              "(you can type into it in the new document)?", vbYesNo + vbQuestion, "Extra instructions") = vbYes Then
        extra = Tr("placeholderExtra")
    End If

    Application.ScreenUpdating = False

    ' 1) initial prompt (editable text file, see LoadInitialPrompt)
    outTxt = ChooseInitialPrompt() & vbCr & vbCr
    If Len(Trim$(extra)) > 0 Then
        outTxt = outTxt & Tr("extraTitle") & vbCr & extra & vbCr & vbCr
    End If

    ' 2) format guide
    outTxt = outTxt & "---" & vbCr & vbCr & Tr("legendTitle") & vbCr & Tr("legend") & vbCr & vbCr
    outTxt = outTxt & Tr("countLabel") & n & vbCr & vbCr & "---" & vbCr & vbCr

    ' 3) contract in Markdown with inline comments
    outTxt = outTxt & Tr("contractTitle") & vbCr & vbCr & BuildMarkdown(oDoc)

    ' 4) closing reminder
    outTxt = outTxt & "---" & vbCr & vbCr & Tr("closing")

    Set nDoc = Documents.Add
    nDoc.Content.Text = outTxt
    If gLang = "fa" Then
        nDoc.Content.ParagraphFormat.ReadingOrder = wdReadingOrderRtl
    Else
        nDoc.Content.ParagraphFormat.ReadingOrder = wdReadingOrderLtr
    End If
    nDoc.Content.Copy
    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "Done. Comments: " & n & vbCr & "The prompt is in the new document and copied to the clipboard." & vbCr & "If you edited placeholders, copy the text again (Ctrl+A, Ctrl+C).", vbInformation
    Exit Sub

Fail:
    Application.ScreenUpdating = oldScreenUpdating
    MsgBox "Could not create the prompt: " & Err.Description, vbExclamation, "Export contract prompt"
End Sub

' ------------------------------------------------------------
'  Language detection: Persian/Arabic letters vs Latin letters
' ------------------------------------------------------------
Private Function DetectLanguage(oDoc As Document) As String
    Dim s As String, i As Long, ch As Long, ar As Long, la As Long
    s = Left$(oDoc.Content.Text, 30000)
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        If (ch >= &H600& And ch <= &H6FF&) Or (ch >= &H750& And ch <= &H77F&) _
           Or (ch >= &HFB50& And ch <= &HFEFF&) Then
            ar = ar + 1
        ElseIf (ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Then
            la = la + 1
        End If
    Next i
    If ar > la Then DetectLanguage = "fa" Else DetectLanguage = "en"
End Function

' ------------------------------------------------------------
'  Read all comments into arrays (replies are merged into parent)
' ------------------------------------------------------------
Private Function LoadComments(oDoc As Document) As Long
    Dim c As Comment, par As Comment, i As Long, k As Long, pIdx As Long

    gCnt = oDoc.Comments.Count
    ReDim gStart(1 To gCnt)
    ReDim gEnd(1 To gCnt)
    ReDim gNum(1 To gCnt)
    ReDim gValid(1 To gCnt)
    ReDim gText(1 To gCnt)
    ReDim gAuthor(1 To gCnt)

    For Each c In oDoc.Comments
        i = i + 1
        gValid(i) = False
        If c.Scope.StoryType = wdMainTextStory Then
            gStart(i) = c.Scope.Start
            gEnd(i) = c.Scope.End
            gText(i) = CleanInline(c.Range.Text)
            gAuthor(i) = c.Author
            gValid(i) = True

            If Not INCLUDE_RESOLVED Then
                On Error Resume Next
                If c.Done Then gValid(i) = False
                On Error GoTo 0
            End If

            Set par = Nothing
            On Error Resume Next
            Set par = c.Ancestor            ' Word 2013+
            On Error GoTo 0
            If Not par Is Nothing Then
                gValid(i) = False
                pIdx = par.Index
                gText(pIdx) = gText(pIdx) & " | " & Tr("reply") & " (" & c.Author & "): " & gText(i)
            End If
        End If
    Next c

    For i = 1 To gCnt
        If gValid(i) Then
            k = k + 1
            gNum(i) = k
        End If
    Next i
    LoadComments = k
End Function

Private Function CleanInline(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(11), " ")
    s = Replace(s, Chr(7), " ")
    CleanInline = Trim$(s)
End Function

Private Function CommentTag(ByVal i As Long) As String
    CommentTag = "{{C" & gNum(i) & " (" & gAuthor(i) & "): " & gText(i) & "}}"
End Function

' ------------------------------------------------------------
'  Text of a range with comment markers inserted:
'    [[C1| commented text ]] {{C1 (Author): comment}}
' ------------------------------------------------------------
Private Function Annotate(rng As Range) As String
    Dim txt As String, tl As Long, base As Long, rEnd As Long
    Dim i As Long, j As Long, m As Long, off As Long
    Dim kKey() As Long, kOff() As Long, kStr() As String
    Dim hK As Long, hO As Long, hS As String
    Dim res As String, last As Long

    txt = rng.Text
    tl = Len(txt)
    Do While tl > 0
        If Mid$(txt, tl, 1) = vbCr Or Mid$(txt, tl, 1) = Chr(7) Then
            tl = tl - 1
        Else
            Exit Do
        End If
    Loop
    txt = Left$(txt, tl)

    base = rng.Start
    rEnd = rng.End
    ReDim kKey(1 To 2 * gCnt + 1)
    ReDim kOff(1 To 2 * gCnt + 1)
    ReDim kStr(1 To 2 * gCnt + 1)

    For i = 1 To gCnt
        If gValid(i) Then
            If gStart(i) = gEnd(i) Then
                ' comment without selected text
                If gStart(i) >= base And gStart(i) < rEnd Then
                    off = gStart(i) - base: If off > tl Then off = tl
                    m = m + 1: kOff(m) = off: kKey(m) = off * 2 + 1
                    kStr(m) = " " & CommentTag(i) & " "
                End If
            Else
                ' A selection may cross paragraph boundaries. The opening marker
                ' belongs to the first affected paragraph and the closing marker
                ' to the last; the marker remains open across intermediate text.
                If gStart(i) >= base And gStart(i) < rEnd Then
                    off = gStart(i) - base: If off > tl Then off = tl
                    m = m + 1: kOff(m) = off: kKey(m) = off * 2 + 1
                    kStr(m) = "[[C" & gNum(i) & "| "
                End If
                If gEnd(i) > base And gEnd(i) <= rEnd Then
                    off = gEnd(i) - base: If off > tl Then off = tl
                    m = m + 1: kOff(m) = off: kKey(m) = off * 2
                    kStr(m) = " ]] " & CommentTag(i) & " "
                End If
            End If
        End If
    Next i

    ' insertion sort by key
    For i = 2 To m
        hK = kKey(i): hO = kOff(i): hS = kStr(i)
        j = i - 1
        Do While j >= 1
            If kKey(j) > hK Then
                kKey(j + 1) = kKey(j): kOff(j + 1) = kOff(j): kStr(j + 1) = kStr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        kKey(j + 1) = hK: kOff(j + 1) = hO: kStr(j + 1) = hS
    Next i

    last = 0
    For i = 1 To m
        res = res & Mid$(txt, last + 1, kOff(i) - last) & kStr(i)
        last = kOff(i)
    Next i
    res = res & Mid$(txt, last + 1)

    res = Replace(res, Chr(11), " ")
    res = Replace(res, vbTab, " ")
    Annotate = res
End Function

' ------------------------------------------------------------
'  Whole document -> Markdown
' ------------------------------------------------------------
Private Function BuildMarkdown(oDoc As Document) As String
    Dim p As Paragraph, r As Range, t As Table
    Dim s As String, pre As String, ls As String, sb As String
    Dim skipUntil As Long, lvl As Long, lt As Long

    For Each p In oDoc.Paragraphs
        Set r = p.Range
        If r.Start >= skipUntil Then
            If r.Information(wdWithInTable) Then
                Set t = r.Tables(1)
                sb = sb & TableToMd(t) & vbCr
                skipUntil = t.Range.End
            Else
                s = Trim$(Annotate(r))
                If Len(s) > 0 Then
                    pre = ""
                    lvl = p.OutlineLevel
                    If lvl >= 1 And lvl <= MAX_HEADING Then pre = String$(lvl, "#") & " "

                    lt = r.ListFormat.ListType
                    If lt = wdListBullet Or lt = wdListPictureBullet Then
                        If pre = "" Then pre = "- "
                    ElseIf lt <> wdListNoNumbering Then
                        ls = r.ListFormat.ListString          ' keep original numbering (e.g. 3-2)
                        If Len(ls) > 0 Then pre = pre & ls & " "
                    End If
                    sb = sb & pre & s & vbCr & vbCr
                End If
            End If
        End If
    Next p
    BuildMarkdown = sb
End Function

Private Function TableToMd(t As Table) As String
    Dim c As Cell, s As String, ln As String, res As String
    Dim lastRow As Long, cols As Long, hdr As Boolean

    For Each c In t.Range.Cells
        If c.RowIndex <> lastRow Then
            If lastRow <> 0 Then res = res & CloseRow(ln, cols, hdr)
            ln = "|": cols = 0
            lastRow = c.RowIndex
        End If
        s = Annotate(c.Range)
        s = Replace(s, "|", "\|")
        s = Replace(s, vbCr, "<br>")
        ln = ln & " " & Trim$(s) & " |"
        cols = cols + 1
    Next c
    If lastRow <> 0 Then res = res & CloseRow(ln, cols, hdr)
    TableToMd = res
End Function

Private Function CloseRow(ByVal ln As String, ByVal cols As Long, ByRef hdr As Boolean) As String
    Dim r As String, i As Long
    r = ln & vbCr
    If Not hdr Then
        r = r & "|"
        For i = 1 To cols: r = r & " --- |": Next i
        r = r & vbCr
        hdr = True
    End If
    CloseRow = r
End Function

' ------------------------------------------------------------
'  Initial prompt: built-in default per language; user is asked
'  whether to keep it or type a custom one
' ------------------------------------------------------------
Private Function ChooseInitialPrompt() As String
    Dim langName As String
    If gLang = "fa" Then langName = "Persian" Else langName = "English"
    If MsgBox("Contract language detected: " & langName & vbCr & vbCr & _
              "Use the built-in default initial prompt?" & vbCr & vbCr & _
              "Yes = use default prompt" & vbCr & _
              "No = leave a placeholder; write your own prompt in the new document", _
              vbYesNo + vbQuestion, "Initial prompt") = vbYes Then
        ChooseInitialPrompt = Tr("defaultPrompt")
    Else
        ChooseInitialPrompt = Tr("placeholderPrompt")
    End If
End Function

Private Function HexVal(ByVal h As String) As Long
    Dim k As Long, d As Long, v As Long
    For k = 1 To Len(h)
        d = InStr("0123456789ABCDEF", UCase$(Mid$(h, k, 1))) - 1
        If d < 0 Then d = 0
        v = v * 16 + d
    Next k
    HexVal = v
End Function

Private Function U(ByVal s As String) As String
    Dim i As Long, r As String
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 2) = "\u" And i + 5 <= Len(s) Then
            r = r & ChrW(HexVal(Mid$(s, i + 2, 4)))
            i = i + 6
        ElseIf Mid$(s, i, 2) = "\n" Then
            r = r & vbCr
            i = i + 2
        Else
            r = r & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    U = r
End Function

' ------------------------------------------------------------
'  Localized texts (fa / en)
' ------------------------------------------------------------
Private Function Tr(ByVal key As String) As String
    Dim fa As Boolean, rr As String
    fa = (gLang = "fa")
    rr = ""
    Select Case key
    Case "defaultPrompt"
        If fa Then
            rr = rr & U("\u0634\u0645\u0627 \u06CC\u06A9 \u0645\u0634\u0627\u0648\u0631 \u062D\u0642\u0648\u0642\u06CC \u0648 \u0645\u062A\u062E\u0635\u0635 \u062A\u0646\u0638\u06CC\u0645 \u0642\u0631\u0627\u0631\u062F\u0627\u062F \u0628\u0627 \u062A\u062C\u0631\u0628\u0647 \u0647\u0633\u062A\u06CC\u062F. \u062F\u0631 ")
            rr = rr & U("\u0627\u062F\u0627\u0645\u0647\u060C \u0645\u062A\u0646 \u06A9\u0627\u0645\u0644 \u06CC\u06A9 \u0642\u0631\u0627\u0631\u062F\u0627\u062F \u0628\u0647 \u0635\u0648\u0631\u062A Markdown \u0622\u0645\u062F\u0647 \u0627\u0633\u062A. \u0646\u06A9\u0627\u062A \u0648")
            rr = rr & U(" \u0646\u0638\u0631\u0627\u062A \u0645\u0646 \u062F\u0631\u0648\u0646 \u062E\u0648\u062F \u0645\u062A\u0646\u060C \u062F\u0642\u06CC\u0642\u0627\u064B \u062F\u0631 \u0647\u0645\u0627\u0646 \u0628\u0646\u062F\u06CC \u06A9\u0647 \u0628\u0647 \u0622\u0646 \u0645\u0631\u0628\u0648\u0637 \u0645")
            rr = rr & U("\u06CC\u200C\u0634\u0648\u062F\u060C \u0642\u0631\u0627\u0631 \u062F\u0627\u062F\u0647 \u0634\u062F\u0647 \u0627\u0633\u062A.\n")
            rr = rr & U("\n")
            rr = rr & U("\u0648\u0638\u06CC\u0641\u0647 \u0634\u0645\u0627:\n")
            rr = rr & U("\u06F1. \u0627\u0628\u062A\u062F\u0627 \u06A9\u0644 \u0642\u0631\u0627\u0631\u062F\u0627\u062F \u0631\u0627 \u0628\u062E\u0648\u0627\u0646\u06CC\u062F \u0648 \u0633\u0627\u062E\u062A\u0627\u0631\u060C \u0637\u0631\u0641\u06CC\u0646\u060C \u0645\u0648\u0636\u0648\u0639 \u0648 \u062A\u0639\u0647\u062F")
            rr = rr & U("\u0627\u062A \u0622\u0646 \u0631\u0627 \u0628\u0641\u0647\u0645\u06CC\u062F.\n")
            rr = rr & U("\u06F2. \u0633\u067E\u0633 \u0646\u0638\u0631\u0627\u062A \u0645\u0646 \u0631\u0627 \u06CC\u06A9\u06CC\u200C\u06CC\u06A9\u06CC \u0628\u0631\u0631\u0633\u06CC \u06A9\u0646\u06CC\u062F. \u0647\u0631 \u0646\u0638\u0631 \u0631\u0627 \u0647\u0645\u0631\u0627\u0647 \u0628\u0627 \u0628\u0646")
            rr = rr & U("\u062F\u06CC \u06A9\u0647 \u0628\u0647 \u0622\u0646 \u0686\u0633\u0628\u06CC\u062F\u0647 \u0648 \u0647\u0645\u0686\u0646\u06CC\u0646 \u06A9\u0644 \u0642\u0631\u0627\u0631\u062F\u0627\u062F (\u0628\u0646\u062F\u0647\u0627\u06CC \u0645\u0631\u062A\u0628\u0637\u060C \u062A\u0639\u0627\u0631\u06CC\u0641")
            rr = rr & U(" \u0648 \u062A\u0639\u0627\u0631\u0636\u200C\u0647\u0627\u06CC \u0627\u062D\u062A\u0645\u0627\u0644\u06CC) \u062F\u0631 \u0646\u0638\u0631 \u0628\u06AF\u06CC\u0631\u06CC\u062F.\n")
            rr = rr & U("\u06F3. \u0628\u0631\u0627\u06CC \u0647\u0631 \u0646\u0638\u0631 \u0627\u06CC\u0646 \u0645\u0648\u0627\u0631\u062F \u0631\u0627 \u0627\u0631\u0627\u0626\u0647 \u062F\u0647\u06CC\u062F: (\u0627\u0644\u0641) \u062A\u062D\u0644\u06CC\u0644 \u0634\u0645\u0627\u060C (\u0628)")
            rr = rr & U(" \u062F\u0631 \u0635\u0648\u0631\u062A \u0646\u06CC\u0627\u0632\u060C \u067E\u06CC\u0634\u0646\u0647\u0627\u062F \u0645\u062A\u0646 \u0627\u0635\u0644\u0627\u062D\u06CC \u0628\u0646\u062F\u060C (\u062C) \u0631\u06CC\u0633\u06A9 \u06CC\u0627 \u0646\u0627\u0633\u0627\u0632\u06AF\u0627\u0631\u06CC")
            rr = rr & U(" \u0628\u0627 \u0633\u0627\u06CC\u0631 \u0628\u0646\u062F\u0647\u0627.\n")
            rr = rr & U("\u06F4. \u062F\u0631 \u067E\u0627\u06CC\u0627\u0646\u060C \u0645\u0633\u0627\u0626\u0644 \u062F\u06CC\u06AF\u0631\u06CC \u0631\u0627 \u06A9\u0647 \u062E\u0648\u062F\u062A\u0627\u0646 \u062F\u06CC\u062F\u06CC\u062F \u0648 \u0645\u0646 \u0631\u0648\u06CC \u0622\u0646 \u0646\u0638\u0631 ")
            rr = rr & U("\u0646\u06AF\u0630\u0627\u0634\u062A\u0647\u200C\u0627\u0645 \u0641\u0647\u0631\u0633\u062A \u06A9\u0646\u06CC\u062F.\n")
            rr = rr & U("\n")
            rr = rr & U("\u067E\u0627\u0633\u062E \u0631\u0627 \u0628\u0647 \u0632\u0628\u0627\u0646 \u0641\u0627\u0631\u0633\u06CC \u0628\u0646\u0648\u06CC\u0633\u06CC\u062F.")
        Else
            rr = rr & U("You are an experienced legal advisor and contract drafting e")
            rr = rr & U("xpert. Below is the full text of a contract in Markdown. I h")
            rr = rr & U("ave placed my own notes and comments inside the text, right ")
            rr = rr & U("at the clause they refer to.\n")
            rr = rr & U("\n")
            rr = rr & U("Your task:\n")
            rr = rr & U("1. First read the whole contract and understand its structur")
            rr = rr & U("e, parties, subject matter and obligations.\n")
            rr = rr & U("2. Then go through my comments one by one. Consider each com")
            rr = rr & U("ment together with the clause it is attached to AND the rest")
            rr = rr & U(" of the contract (related clauses, definitions, possible con")
            rr = rr & U("flicts).\n")
            rr = rr & U("3. For each comment provide: (a) your analysis, (b) a sugges")
            rr = rr & U("ted revised wording of the clause if needed, (c) any risk or")
            rr = rr & U(" inconsistency with other clauses.\n")
            rr = rr & U("4. Finally, list any other issues you noticed that I did not")
            rr = rr & U(" comment on.\n")
            rr = rr & U("\n")
            rr = rr & U("Write your answer in English.")
        End If
    Case "legendTitle"
        If fa Then
            rr = rr & U("## \u0631\u0627\u0647\u0646\u0645\u0627\u06CC \u0642\u0627\u0644\u0628 \u0645\u062A\u0646")
        Else
            rr = rr & U("## Format guide")
        End If
    Case "legend"
        If fa Then
            rr = rr & U("\u0645\u062A\u0646 \u0642\u0631\u0627\u0631\u062F\u0627\u062F \u062F\u0631 \u0627\u062F\u0627\u0645\u0647 \u0628\u0627 \u0627\u06CC\u0646 \u0642\u0648\u0627\u0639\u062F \u0622\u0645\u062F\u0647 \u0627\u0633\u062A:\n")
            rr = rr & U("- \u0639\u0646\u0648\u0627\u0646\u200C\u0647\u0627 \u0648 \u0634\u0645\u0627\u0631\u0647\u200C\u06AF\u0630\u0627\u0631\u06CC \u062D\u0641\u0638 \u0634\u062F\u0647\u200C\u0627\u0646\u062F (\u0639\u0644\u0627\u0645\u062A # \u0646\u0634\u0627\u0646\u200C\u062F\u0647\u0646\u062F\u0647 \u0633\u0637\u062D")
            rr = rr & U(" \u0639\u0646\u0648\u0627\u0646 \u0627\u0633\u062A \u0648 \u0634\u0645\u0627\u0631\u0647\u200C\u0647\u0627 \u0647\u0645\u0627\u0646\u200C\u0637\u0648\u0631 \u06A9\u0647 \u062F\u0631 \u0627\u0635\u0644 \u0633\u0646\u062F \u0628\u0648\u062F\u0646\u062F \u0622\u0648\u0631\u062F\u0647 \u0634\u062F\u0647")
            rr = rr & U("\u200C\u0627\u0646\u062F).\n")
            rr = rr & U("- \u0628\u062E\u0634\u06CC \u0627\u0632 \u0645\u062A\u0646 \u06A9\u0647 \u0631\u0648\u06CC \u0622\u0646 \u0646\u0638\u0631 \u06AF\u0630\u0627\u0634\u062A\u0647\u200C\u0627\u0645 \u0628\u06CC\u0646 [[Cn| \u0648 ]] \u0642\u0631\u0627\u0631 \u062F\u0627")
            rr = rr & U("\u0631\u062F \u0648 \u0646\u0638\u0631 \u0645\u0646 \u0628\u0644\u0627\u0641\u0627\u0635\u0644\u0647 \u0628\u0639\u062F \u0627\u0632 \u0622\u0646 \u0628\u0647 \u0634\u06A9\u0644 {{Cn (\u0646\u0648\u06CC\u0633\u0646\u062F\u0647): \u0645\u062A\u0646 \u0646\u0638")
            rr = rr & U("\u0631}} \u0622\u0645\u062F\u0647 \u0627\u0633\u062A.\n")
            rr = rr & U("- \u0627\u06AF\u0631 \u0628\u0631\u0627\u06CC \u06CC\u06A9 \u0646\u0638\u0631 \u067E\u0627\u0633\u062E\u200C\u0647\u0627\u06CC\u06CC \u062B\u0628\u062A \u0634\u062F\u0647 \u0628\u0627\u0634\u062F\u060C \u062F\u0627\u062E\u0644 \u0647\u0645\u0627\u0646 {{...}} ")
            rr = rr & U("\u0628\u0627 \u0628\u0631\u0686\u0633\u0628 \u00AB\u067E\u0627\u0633\u062E\u00BB \u0622\u0645\u062F\u0647 \u0627\u0633\u062A.\n")
            rr = rr & U("- \u0646\u0638\u0631\u06CC \u06A9\u0647 \u0631\u0648\u06CC \u0645\u062A\u0646 \u0645\u0634\u062E\u0635\u06CC \u0646\u06CC\u0633\u062A \u0641\u0642\u0637 \u0628\u0647 \u0634\u06A9\u0644 {{Cn (\u0646\u0648\u06CC\u0633\u0646\u062F\u0647): ...}")
            rr = rr & U("} \u062F\u06CC\u062F\u0647 \u0645\u06CC\u200C\u0634\u0648\u062F.\n")
            rr = rr & U("- \u062C\u062F\u0648\u0644\u200C\u0647\u0627 \u0628\u0647 \u0635\u0648\u0631\u062A \u062C\u062F\u0648\u0644 Markdown \u0647\u0633\u062A\u0646\u062F.")
        Else
            rr = rr & U("The contract text below follows these conventions:\n")
            rr = rr & U("- Headings and numbering are preserved (# marks the heading ")
            rr = rr & U("level; clause numbers are kept as in the original document).\n")
            rr = rr & U("- The part of the text I commented on is enclosed between [[")
            rr = rr & U("Cn| and ]]. My comment follows immediately as {{Cn (Author):")
            rr = rr & U(" comment text}}.\n")
            rr = rr & U("- If a comment has replies, they appear inside the same {{..")
            rr = rr & U(".}} labelled 'Reply'.\n")
            rr = rr & U("- A comment that is not attached to a selected text appears ")
            rr = rr & U("only as {{Cn (Author): ...}}.\n")
            rr = rr & U("- Tables are in Markdown table format.")
        End If
    Case "contractTitle"
        If fa Then
            rr = rr & U("## \u0645\u062A\u0646 \u0642\u0631\u0627\u0631\u062F\u0627\u062F")
        Else
            rr = rr & U("## Contract text")
        End If
    Case "countLabel"
        If fa Then
            rr = rr & U("\u062A\u0639\u062F\u0627\u062F \u0646\u0638\u0631\u0627\u062A: ")
        Else
            rr = rr & U("Total comments: ")
        End If
    Case "extraTitle"
        If fa Then
            rr = rr & U("## \u062F\u0633\u062A\u0648\u0631\u0627\u0644\u0639\u0645\u0644\u200C\u0647\u0627\u06CC \u062A\u06A9\u0645\u06CC\u0644\u06CC")
        Else
            rr = rr & U("## Additional instructions")
        End If
    Case "closing"
        If fa Then
            rr = rr & U("\u0627\u06A9\u0646\u0648\u0646 \u0628\u0631 \u0627\u0633\u0627\u0633 \u06A9\u0644 \u0642\u0631\u0627\u0631\u062F\u0627\u062F \u0648 \u0646\u0638\u0631\u0627\u062A \u062F\u0631\u0648\u0646\u200C\u0645\u062A\u0646\u06CC \u0645\u0646 \u062F\u0631 \u0628\u0627\u0644\u0627\u060C \u0648\u0638\u06CC\u0641\u0647")
            rr = rr & U("\u200C\u0627\u06CC \u0631\u0627 \u06A9\u0647 \u062F\u0631 \u0627\u0628\u062A\u062F\u0627\u06CC \u067E\u0631\u0627\u0645\u067E\u062A \u062A\u0648\u0636\u06CC\u062D \u062F\u0627\u062F\u0647 \u0634\u062F \u0627\u0646\u062C\u0627\u0645 \u0628\u062F\u0647.")
        Else
            rr = rr & U("Now, based on the full contract and my in-text comments abov")
            rr = rr & U("e, carry out the task described at the beginning of this pro")
            rr = rr & U("mpt.")
        End If
    Case "reply"
        If fa Then
            rr = rr & U("\u067E\u0627\u0633\u062E")
        Else
            rr = rr & U("Reply")
        End If
    Case "askTitle"
        If fa Then
            rr = rr & U("\u062F\u0633\u062A\u0648\u0631 \u062A\u06A9\u0645\u06CC\u0644\u06CC")
        Else
            rr = rr & U("Extra instructions")
        End If
    Case "askExtra"
        If fa Then
            rr = rr & U("\u0627\u062E\u062A\u06CC\u0627\u0631\u06CC: \u06CC\u06A9 \u062F\u0633\u062A\u0648\u0631 \u062A\u06A9\u0645\u06CC\u0644\u06CC \u0628\u0631\u0627\u06CC \u0647\u0648\u0634 \u0645\u0635\u0646\u0648\u0639\u06CC \u0628\u0646\u0648\u06CC\u0633\u06CC\u062F (\u0628\u0631\u0627\u06CC \u0631\u062F \u06A9\u0631")
            rr = rr & U("\u062F\u0646\u060C \u062E\u0627\u0644\u06CC \u0628\u06AF\u0630\u0627\u0631\u06CC\u062F).")
        Else
            rr = rr & U("Optional: type an extra instruction for the AI (leave empty ")
            rr = rr & U("to skip).")
        End If
    Case "done"
        If fa Then
            rr = rr & U("\u067E\u0631\u0627\u0645\u067E\u062A \u0633\u0627\u062E\u062A\u0647 \u0634\u062F \u0648 \u062F\u0631 \u06A9\u0644\u06CC\u067E\u200C\u0628\u0648\u0631\u062F \u06A9\u067E\u06CC \u0634\u062F. \u062A\u0639\u062F\u0627\u062F \u0646\u0638\u0631\u0627\u062A: ")
        Else
            rr = rr & U("Prompt created and copied to the clipboard. Comments: ")
        End If
    Case "askKeep"
        If fa Then
            rr = U("\u0622\u06CC\u0627 \u0627\u06CC\u0646 \u067E\u0631\u0627\u0645\u067E\u062A \u0627\u0628\u062A\u062F\u0627\u06CC\u06CC \u0645\u0646\u0627\u0633\u0628 \u0627\u0633\u062A\u061F (\u0628\u0644\u0647 = \u0627\u0633\u062A\u0641\u0627\u062F\u0647\u060C \u062E\u06CC\u0631 = \u0648\u0627\u0631\u062F \u06A9\u0631\u062F\u0646 \u067E\u0631\u0627\u0645\u067E\u062A \u062F\u0644\u062E\u0648\u0627\u0647)")
        Else
            rr = U("Is this initial prompt OK? (Yes = use it, No = enter your own)")
        End If
    Case "askKeepTitle"
        If fa Then
            rr = U("\u067E\u0631\u0627\u0645\u067E\u062A \u0627\u0628\u062A\u062F\u0627\u06CC\u06CC")
        Else
            rr = U("Initial prompt")
        End If
    Case "askCustom"
        If fa Then
            rr = U("\u067E\u0631\u0627\u0645\u067E\u062A \u062F\u0644\u062E\u0648\u0627\u0647 \u062E\u0648\u062F \u0631\u0627 \u0648\u0627\u0631\u062F \u06A9\u0646\u06CC\u062F:")
        Else
            rr = U("Enter your own initial prompt:")
        End If
    Case "placeholderPrompt"
        If fa Then
            rr = U("[\u067E\u0631\u0627\u0645\u067E\u062A \u0627\u0628\u062A\u062F\u0627\u06CC\u06CC \u062E\u0648\u062F \u0631\u0627 \u0628\u0647 \u062C\u0627\u06CC \u0627\u06CC\u0646 \u062E\u0637 \u0628\u0646\u0648\u06CC\u0633\u06CC\u062F]")
        Else
            rr = U("[Write your initial prompt here instead of this line]")
        End If
    Case "placeholderExtra"
        If fa Then
            rr = U("[\u062F\u0633\u062A\u0648\u0631\u0627\u0644\u0639\u0645\u0644 \u062A\u06A9\u0645\u06CC\u0644\u06CC \u0631\u0627 \u0627\u06CC\u0646\u062C\u0627 \u0628\u0646\u0648\u06CC\u0633\u06CC\u062F \u06CC\u0627 \u0627\u06CC\u0646 \u0628\u062E\u0634 \u0631\u0627 \u062D\u0630\u0641 \u06A9\u0646\u06CC\u062F]")
        Else
            rr = U("[Write your extra instructions here, or delete this section]")
        End If
    End Select
    Tr = rr
End Function
