#Requires AutoHotkey v2.0
#Include "..\RteClient2.ahk"
; Joins the paragraphs the selection touches into one, keeping the last paragraph mark: text copied from a PDF, with a
; paragraph for every printed line, becomes running text again. A space goes where two lines meet without one (none
; after a hyphen). The text keeps its formatting (unlike Clean up pasted text). One undo step.
if Rte.JoinParagraphs()
    Rte.SetStatus("Lines joined.")
else
    Rte.SetStatus("Select text across two or more paragraphs (not in a table) first.")
