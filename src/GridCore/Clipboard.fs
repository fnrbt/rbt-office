/// Cells as the text spreadsheets put on the clipboard.
module Rbt.GridCore.Clipboard

/// Selection as text for the clipboard: cells separated by tabs, rows by line
/// feeds; a cell holding a tab, a line break or a quote is quoted, the way
/// Excel and Sheets write and read it.
let textOfRows (rows: string array array) : string =
    let field (text: string) =
        if text.IndexOf '\t' >= 0 || text.IndexOf '\n' >= 0 || text.IndexOf '\r' >= 0 || text.IndexOf '"' >= 0 then
            "\"" + text.Replace("\"", "\"\"") + "\""
        else text
    rows |> Array.map (fun row -> row |> Array.map field |> String.concat "\t") |> String.concat "\n"

/// The rows and cells of that text.
let rowsOfText (text: string) : string array array =
    let rows = ResizeArray<string array>()
    let row = ResizeArray<string>()
    let field = System.Text.StringBuilder()
    let mutable quoted = false
    let mutable atFieldStart = true
    let mutable i = 0
    let endField () =
        row.Add (field.ToString())
        field.Clear() |> ignore
        atFieldStart <- true
    let endRow () =
        endField ()
        rows.Add (row.ToArray())
        row.Clear()
    while i < text.Length do
        let ch = text.[i]
        if quoted then
            if ch = '"' then
                if i + 1 < text.Length && text.[i + 1] = '"' then
                    field.Append '"' |> ignore
                    i <- i + 1
                else quoted <- false
            else field.Append ch |> ignore
        elif ch = '"' && atFieldStart then
            quoted <- true
            atFieldStart <- false
        elif ch = '\t' then endField ()
        elif ch = '\r' then
            if i + 1 < text.Length && text.[i + 1] = '\n' then i <- i + 1
            endRow ()
        elif ch = '\n' then endRow ()
        else
            field.Append ch |> ignore
            atFieldStart <- false
        i <- i + 1
    if field.Length > 0 || row.Count > 0 then endRow ()
    rows.ToArray()
