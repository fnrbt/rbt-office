/// A grid of records: rows and columns are known by id, never by where they
/// are, so an edit, a paste or a fill reaches the right record however the rows are
/// sorted, filtered or changed by someone else meanwhile. What a cell shows and how it is
/// edited is the host's; the grid scrolls, selects, and says what was changed.
module Rbt.GridCore.RecordGrid

open System.Collections.Generic
open Fable.Core
open Fable.Core.JsInterop
open Rbt.GridCore

type Element = obj

/// An editor the host opened in a cell.
type CellEditor =
    /// Finish with what was entered (calls the `finish` it was given).
    abstract commit: unit -> unit
    abstract cancel: unit -> unit

/// What a grid shows, given by its host.
type GridSource =
    abstract rowCount: unit -> int
    /// The record in a row; null for a band, and for a row that is not loaded yet.
    abstract rowId: row: int -> string
    /// Where a record is, -1 when it is not shown.
    abstract rowIndex: rowId: string -> int
    /// A row across the whole grid that is no record (the heading of a group).
    abstract isBand: row: int -> bool
    abstract drawBand: element: Element * row: int -> unit
    abstract columnCount: unit -> int
    abstract columnId: column: int -> string
    abstract columnWidth: column: int -> float
    /// How many columns stay in place at the left.
    abstract frozenColumns: unit -> int
    /// Changes (by identity) when the cell has to be drawn again.
    abstract cellVersion: row: int * column: int -> obj
    /// Fill an empty element.
    abstract drawCell: element: Element * row: int * column: int -> unit
    abstract drawColumnHeader: element: Element * column: int -> unit
    abstract drawRowHeader: element: Element * row: int -> unit
    abstract drawCorner: element: Element -> unit
    /// What follows the last column's header (a button that adds a column); it has the room to the right of it.
    abstract drawTail: element: Element -> unit
    /// "text": the grid's own box. "custom": `openEditor`. "toggle": `toggle`. "none": read-only.
    abstract editorKind: rowId: string * columnId: string -> string
    abstract editText: rowId: string * columnId: string -> string
    /// `seed` is what was typed to open it, or null. `finish` takes the new value (undefined: unchanged)
    /// and the key that ended it ("Enter", "Tab", "Shift+Tab" or "").
    abstract openEditor: element: Element * rowId: string * columnId: string * seed: string * finish: System.Action<obj, string> -> CellEditor
    abstract toggle: rowId: string * columnId: string -> unit
    /// A cell's value as it is stored, and as text for other programs.
    abstract value: rowId: string * columnId: string -> obj
    abstract copyText: rowId: string * columnId: string -> string
    /// Cells changed in one go (one undo step): each `{ rowId, columnId }` with the `text` entered or the
    /// `value` copied from column `from`. A paste past the last row has `newRow` (0, 1 ...) and no rowId.
    /// `kind`: "edit", "paste", "fill" or "clear".
    abstract change: changes: obj array * kind: string -> unit
    abstract undo: unit -> unit
    abstract redo: unit -> unit
    abstract openRow: rowId: string -> unit
    abstract selectionChanged: selection: obj -> unit
    abstract columnResized: columnId: string * width: float -> unit
    /// True when the host shows a menu there. `rowId` is null on a column header, `columnId` on a row header.
    abstract contextMenu: rowId: string * columnId: string * clientX: float * clientY: float -> bool
    /// The rows in view, for a host that loads them as they are reached.
    abstract rowsShown: first: int * last: int -> unit

[<Emit("document.createElement($0)")>]
let private createElement (tag: string) : Element = jsNative
[<Emit("$0.appendChild($1)")>]
let private append (parent: Element) (child: Element) : unit = jsNative
[<Emit("$0.remove()")>]
let private remove (el: Element) : unit = jsNative
[<Emit("$0.replaceChildren()")>]
let private empty (el: Element) : unit = jsNative
[<Emit("$0.parentNode === $1")>]
let private isIn (el: Element) (parent: Element) : bool = jsNative
[<Emit("$0.className = $1")>]
let private setClass (el: Element) (name: string) : unit = jsNative
[<Emit("$0.style.cssText = $1")>]
let private setCss (el: Element) (css: string) : unit = jsNative
[<Emit("$0.style[$1] = $2")>]
let private setStyle (el: Element) (name: string) (value: string) : unit = jsNative
[<Emit("$0.setAttribute($1, $2)")>]
let private setAttribute (el: Element) (name: string) (value: string) : unit = jsNative
[<Emit("$0.removeAttribute($1)")>]
let private removeAttribute (el: Element) (name: string) : unit = jsNative
[<Emit("$0.addEventListener($1, $2, $3)")>]
let private listenRaw (el: Element) (name: string) (handler: obj) (options: obj) : unit = jsNative
[<Emit("$0.removeEventListener($1, $2, $3)")>]
let private unlistenRaw (el: Element) (name: string) (handler: obj) (options: obj) : unit = jsNative
[<Emit("$0.preventDefault()")>]
let private preventDefault (e: obj) : unit = jsNative
[<Emit("$0.focus({ preventScroll: true })")>]
let private focus (el: Element) : unit = jsNative
[<Emit("$0 != null && $0.closest != null ? $0.closest($1) : null")>]
let private closest (el: Element) (selector: string) : Element = jsNative
[<Emit("$0 != null && $0.contains($1)")>]
let private contains (el: Element) (other: Element) : bool = jsNative
[<Emit("$0.getBoundingClientRect()")>]
let private boxOf (el: Element) : obj = jsNative
[<Emit("$0 === $1")>]
let private same (a: obj) (b: obj) : bool = jsNative
[<Emit("$0 == null")>]
let private missing (value: obj) : bool = jsNative
[<Emit("undefined")>]
let private undefined : obj = jsNative
[<Emit("requestAnimationFrame($0)")>]
let private onFrame (f: unit -> unit) : unit = jsNative
[<Emit("setInterval($0, 50)")>]
let private everyTick (f: unit -> unit) : int = jsNative
[<Emit("clearInterval($0)")>]
let private stopTick (timer: int) : unit = jsNative
[<Emit("(function (el, f) { var o = new ResizeObserver(function () { f(); }); o.observe(el); return function () { o.disconnect(); }; })($0, $1)")>]
let private onResize (el: Element) (f: unit -> unit) : unit -> unit = jsNative
[<Emit("$0.ctrlKey || $0.metaKey")>]
let private isCommand (e: obj) : bool = jsNative

/// The room after the last column.
let private tailWidth = 48.0

type private Node =
    { Element: Element
      mutable Row: int
      mutable Col: int
      /// The record, column and version it was last drawn from.
      mutable RowId: string
      mutable ColId: string
      mutable Version: obj
      mutable Epoch: int
      mutable Place: string
      mutable Seen: int }

type private Editing =
    { RowId: string
      ColId: string
      Holder: Element
      Editor: CellEditor }

let private sheetCss =
    ".rb-grid{position:relative;overflow:auto;width:100%;height:100%;box-sizing:border-box;outline:none;background:var(--rb-grid-background,#fff);color:var(--rb-grid-text,#1f2328);font:inherit}"
    + ".rb-grid-content{position:relative;outline:none}"
    + ".rb-grid-pane{position:sticky;width:0;height:0}"
    + ".rb-grid-cell,.rb-grid-band,.rb-grid-column,.rb-grid-row,.rb-grid-corner{position:absolute;box-sizing:border-box;overflow:hidden;white-space:nowrap;user-select:none;background:var(--rb-grid-background,#fff);contain:strict;display:flex;align-items:center}"
    + ".rb-grid-cell{padding:0 8px;gap:4px;border-right:1px solid var(--rb-grid-line,#e4e6ea);border-bottom:1px solid var(--rb-grid-line,#e4e6ea);cursor:default}"
    + ".rb-grid-band{border-bottom:1px solid var(--rb-grid-line,#e4e6ea)}"
    + ".rb-grid-column,.rb-grid-corner,.rb-grid-row{border-right:1px solid var(--rb-grid-line,#e4e6ea);border-bottom:1px solid var(--rb-grid-line,#e4e6ea);background:var(--rb-grid-header,#f7f8fa)}"
    + ".rb-grid-column{padding:0 8px;gap:6px}"
    + ".rb-grid-row{background:var(--rb-grid-background,#fff)}"
    + ".rb-grid-tail{position:absolute;display:flex;align-items:center;justify-content:center}"
    + ".rb-grid-resize{position:absolute;top:0;right:0;width:6px;height:100%;cursor:col-resize}"
    + ".rb-grid-resize:hover{background:var(--rb-grid-accent,#2563eb)}"
    + ".rb-grid-selection{position:absolute;pointer-events:none;box-sizing:border-box;background:var(--rb-grid-selection,rgba(37,99,235,.1));z-index:2}"
    + ".rb-grid-active{position:absolute;pointer-events:none;box-sizing:border-box;border:2px solid var(--rb-grid-accent,#2563eb);z-index:3}"
    + ".rb-grid-fill{position:absolute;width:8px;height:8px;box-sizing:border-box;background:var(--rb-grid-accent,#2563eb);border:1px solid var(--rb-grid-background,#fff);cursor:crosshair;z-index:4}"
    + ".rb-grid-filling{position:absolute;pointer-events:none;box-sizing:border-box;border:1px dashed var(--rb-grid-accent,#2563eb);z-index:4}"
    + ".rb-grid-editor{position:absolute;box-sizing:border-box;z-index:5;background:var(--rb-grid-background,#fff);outline:2px solid var(--rb-grid-accent,#2563eb);outline-offset:-2px}"
    + ".rb-grid-input{width:100%;height:100%;box-sizing:border-box;padding:0 8px;border:0;outline:0;background:transparent;color:inherit;font:inherit}"

[<AttachMembers>]
type RecordGrid(host: Element, source: GridSource, rowHeight: float, headerHeight: float, rowHeaderWidth: float) as this =
    let cleanups = ResizeArray<unit -> unit>()
    let listenWith (el: Element) (name: string) (options: obj) (handler: obj -> unit) =
        let handler = box (System.Action<obj>(handler))
        listenRaw el name handler options
        cleanups.Add(fun () -> unlistenRaw el name handler options)
    let listen (el: Element) (name: string) (handler: obj -> unit) = listenWith el name (box false) handler
    let element (tag: string) (name: string) (parent: Element) =
        let el = createElement tag
        setClass el name
        append parent el
        el

    let grid = element "div" "rb-grid" host
    let style = element "style" "" grid
    do style?textContent <- sheetCss
    let content = element "div" "rb-grid-content" grid
    do
        setAttribute content "tabindex" "0"
        setAttribute content "role" "grid"
    // Stacked above the body cells: frozen columns, then the headers, then the headers of the frozen columns.
    let pane (css: string) =
        let el = element "div" "rb-grid-pane" content
        setCss el css
        el
    let frozenPane = pane "left:0;z-index:20"
    let columnPane = pane "top:0;z-index:22"
    let rowPane = pane "left:0;z-index:22"
    let cornerPane = pane "top:0;left:0;z-index:23"
    let corner = element "div" "rb-grid-corner" cornerPane
    do
        setCss corner (sprintf "left:0;top:0;width:%fpx;height:%fpx;justify-content:center" rowHeaderWidth headerHeight)
        source.drawCorner corner
    let tail = element "div" "rb-grid-tail" columnPane
    do source.drawTail tail
    let overlay (name: string) (parent: Element) =
        let el = element "div" name parent
        setStyle el "display" "none"
        el
    let selections = [| overlay "rb-grid-selection" content; overlay "rb-grid-selection" frozenPane |]
    let actives = [| overlay "rb-grid-active" content; overlay "rb-grid-active" frozenPane |]
    let fillings = [| overlay "rb-grid-filling" content; overlay "rb-grid-filling" frozenPane |]
    let fillHandle = overlay "rb-grid-fill" content

    let scrollX = ScrollView.horizontal (fun () -> grid)
    let scrollY = ScrollView.vertical (fun () -> grid)
    let mutable disposed = false
    let mutable rowCount = 0
    let mutable colCount = 0
    let mutable frozen = 0
    let mutable rows = Axis.uniformOffsets 0 rowHeight
    let mutable cols = Axis.uniformOffsets 0 0.0
    let mutable widths : float array = [||]

    let cells = Dictionary<float, Node>()
    let bands = Dictionary<int, Node>()
    let columnNodes = Dictionary<int, Node>()
    let rowNodes = Dictionary<int, Node>()
    let freeCells = ResizeArray<Node>()
    let freeBands = ResizeArray<Node>()
    let freeColumns = ResizeArray<Node>()
    let freeRows = ResizeArray<Node>()
    let mutable generation = 0
    let mutable epoch = 0

    // The selection: a block by two opposite corners, the active cell in it, and the records and columns it holds.
    let mutable activeRow = 0
    let mutable activeCol = 0
    let mutable anchorRow = 0
    let mutable anchorCol = 0
    let mutable extentRow = 0
    let mutable extentCol = 0
    let mutable selectedRows : string array = [||]
    let mutable selectedCols : string array = [||]
    let mutable hasSelection = false
    let mutable editing : Editing option = None
    /// What this grid last put on the clipboard: its text, and the cells' stored values.
    let mutable copied : (string * obj array array) option = None
    /// A fill being dragged: the block it goes to.
    let mutable filling : (int * int * int * int) option = None
    let mutable stopDrag : (unit -> unit) = ignore
    let mutable renderScheduled = false

    let bounds () = struct (min anchorRow extentRow, min anchorCol extentCol, max anchorRow extentRow, max anchorCol extentCol)
    let canStand (row: int) = not (source.isBand row)
    /// A block, with its first corner the active cell.
    let setBlock (row: int) (col: int) (toRow: int) (toCol: int) =
        activeRow <- row
        activeCol <- col
        anchorRow <- row
        anchorCol <- col
        extentRow <- toRow
        extentCol <- toCol
    let measure () =
        rowCount <- source.rowCount ()
        colCount <- source.columnCount ()
        frozen <- max 0 (min colCount (source.frozenColumns ()))
        widths <- Array.init colCount source.columnWidth
        rows <- Axis.uniformOffsets rowCount rowHeight
        cols <- Axis.offsetsOf widths
        let top, left = scrollY.Position, scrollX.Position
        scrollX.Extent <- rowHeaderWidth + cols.[colCount] + tailWidth
        scrollY.Extent <- headerHeight + rows.[rowCount]
        setStyle content "width" (string scrollX.LaidOut + "px")
        setStyle content "height" (string scrollY.LaidOut + "px")
        setStyle content "overflow" (if scrollX.IsBounded || scrollY.IsBounded then "clip" else "")
        setAttribute content "aria-rowcount" (string rowCount)
        setAttribute content "aria-colcount" (string colCount)
        if scrollY.IsBounded then scrollY.Position <- top
        if scrollX.IsBounded then scrollX.Position <- left
    let roomX () : float = unbox grid?clientWidth - rowHeaderWidth
    let roomY () : float = unbox grid?clientHeight - headerHeight

    let place (node: Node) (parent: Element) (x: float) (y: float) (w: float) (h: float) =
        if not (isIn node.Element parent) then
            append parent node.Element
            node.Place <- ""
        let css = sprintf "left:%.2fpx;top:%.2fpx;width:%.2fpx;height:%.2fpx" x y w h
        if node.Place <> css then
            node.Place <- css
            setCss node.Element css
    let newNode (tag: string) =
        let el = createElement "div"
        setClass el tag
        { Element = el; Row = -1; Col = -1; RowId = null; ColId = null; Version = null; Epoch = -1; Place = ""; Seen = 0 }
    let take (free: ResizeArray<Node>) (tag: string) =
        if free.Count = 0 then newNode tag
        else
            let node = free.[free.Count - 1]
            free.RemoveAt(free.Count - 1)
            node
    let giveBack (free: ResizeArray<Node>) (node: Node) =
        node.Epoch <- -1
        node.Place <- ""
        if free.Count < 600 then
            setStyle node.Element "display" "none"
            free.Add node
        else remove node.Element

    let drawOverlays (originX: float) (originY: float) (top: float) =
        let struct (r0, c0, r1, c1) = bounds ()
        let room = roomY ()
        // (The part in view: a selected column may be longer than a browser can draw.)
        let show (el: Element) (inFrozen: bool) (r0: int) (c0: int) (r1: int) (c1: int) =
            let c0 = if inFrozen then c0 else max c0 frozen
            let c1 = if inFrozen then min c1 (frozen - 1) else c1
            let y0 = max rows.[r0] (top - 50.0)
            let y1 = min rows.[r1 + 1] (top + room + 50.0)
            if c1 < c0 || y1 <= y0 then setStyle el "display" "none"
            else
                let x = rowHeaderWidth + cols.[c0] - (if inFrozen then 0.0 else originX)
                setCss el (sprintf "left:%.2fpx;top:%.2fpx;width:%.2fpx;height:%.2fpx" x (headerHeight + y0 - originY) (cols.[c1 + 1] - cols.[c0]) (y1 - y0))
        let shown = hasSelection && rowCount > 0 && colCount > 0
        for i = 0 to 1 do
            let inFrozen = i = 1
            if shown then
                (if r0 = r1 && c0 = c1 then setStyle selections.[i] "display" "none" else show selections.[i] inFrozen r0 c0 r1 c1)
                show actives.[i] inFrozen activeRow activeCol activeRow activeCol
            else
                setStyle selections.[i] "display" "none"
                setStyle actives.[i] "display" "none"
            match filling with
            | Some (r0, c0, r1, c1) -> show fillings.[i] inFrozen r0 c0 r1 c1
            | None -> setStyle fillings.[i] "display" "none"
        if not shown || editing.IsSome || r1 >= rowCount || rows.[r1 + 1] < top || rows.[r1 + 1] > top + room + rowHeight then setStyle fillHandle "display" "none"
        else
            let inFrozen = c1 < frozen
            let parent = if inFrozen then frozenPane else content
            if not (isIn fillHandle parent) then append parent fillHandle
            setCss fillHandle (sprintf "left:%.2fpx;top:%.2fpx" (rowHeaderWidth + cols.[c1 + 1] - 6.0 - (if inFrozen then 0.0 else originX)) (headerHeight + rows.[r1 + 1] - 6.0 - originY))

    let render () =
        if not disposed then
            let top, left = scrollY.Position, scrollX.Position
            let originX, originY = scrollX.OriginAt left, scrollY.OriginAt top
            generation <- generation + 1
            let struct (r0, r1) = Axis.inView rows rowCount 0 top (roomY ())
            let struct (c0, c1) = Axis.inView cols colCount frozen left (roomX ())
            let drawIn (node: Node) (row: int) (col: int) (rowId: string) (colId: string) (version: obj) (draw: Element -> unit) =
                node.Seen <- generation
                if node.Epoch <> epoch || node.Row <> row || node.Col <> col || node.RowId <> rowId || node.ColId <> colId || not (same node.Version version) then
                    node.Epoch <- epoch
                    node.Row <- row
                    node.Col <- col
                    node.RowId <- rowId
                    node.ColId <- colId
                    node.Version <- version
                    empty node.Element
                    draw node.Element
            let cell (row: int) (col: int) (rowId: string) =
                let key = float row * 16384.0 + float col
                let node =
                    match cells.TryGetValue key with
                    | true, node -> node
                    | _ ->
                        let node = take freeCells "rb-grid-cell"
                        cells.[key] <- node
                        setAttribute node.Element "role" "gridcell"
                        node
                if node.Row <> row then setAttribute node.Element "aria-rowindex" (string (row + 1))
                if node.Col <> col then setAttribute node.Element "aria-colindex" (string (col + 1))
                let inFrozen = col < frozen
                place node (if inFrozen then frozenPane else content) (rowHeaderWidth + cols.[col] - (if inFrozen then 0.0 else originX)) (headerHeight + rows.[row] - originY) widths.[col] rowHeight
                drawIn node row col rowId (source.columnId col) (source.cellVersion (row, col)) (fun el -> source.drawCell (el, row, col))
            for row = r0 to r1 do
                let y = headerHeight + rows.[row] - originY
                if source.isBand row then
                    let node =
                        match bands.TryGetValue row with
                        | true, node -> node
                        | _ ->
                            let node = take freeBands "rb-grid-band"
                            bands.[row] <- node
                            node
                    place node rowPane 0.0 y (min (roomX () + rowHeaderWidth) scrollX.Extent) rowHeight
                    // (A band is cheap and says things - counts, totals - that change with other rows.)
                    drawIn node row -1 null null (box generation) (fun el -> source.drawBand (el, row))
                else
                    let rowId = source.rowId row
                    for col = 0 to frozen - 1 do cell row col rowId
                    for col = c0 to c1 do cell row col rowId
                    let node =
                        match rowNodes.TryGetValue row with
                        | true, node -> node
                        | _ ->
                            let node = take freeRows "rb-grid-row"
                            rowNodes.[row] <- node
                            node
                    place node rowPane 0.0 y rowHeaderWidth rowHeight
                    drawIn node row -1 rowId null null (fun el -> source.drawRowHeader (el, row))
            let header (col: int) =
                let node =
                    match columnNodes.TryGetValue col with
                    | true, node -> node
                    | _ ->
                        let node = take freeColumns "rb-grid-column"
                        columnNodes.[col] <- node
                        node
                let inFrozen = col < frozen
                place node (if inFrozen then cornerPane else columnPane) (rowHeaderWidth + cols.[col] - (if inFrozen then 0.0 else originX)) 0.0 widths.[col] headerHeight
                drawIn node -1 col null (source.columnId col) null (fun el ->
                    source.drawColumnHeader (el, col)
                    element "div" "rb-grid-resize" el |> ignore)
            for col = 0 to frozen - 1 do header col
            for col = c0 to c1 do header col
            let sweepBy (nodes: Dictionary<int, Node>) (free: ResizeArray<Node>) =
                let stale = ResizeArray<int>()
                for entry in nodes do
                    if entry.Value.Seen <> generation then stale.Add entry.Key
                for key in stale do
                    giveBack free nodes.[key]
                    nodes.Remove key |> ignore
            let stale = ResizeArray<float>()
            for entry in cells do
                if entry.Value.Seen <> generation then stale.Add entry.Key
            for key in stale do
                giveBack freeCells cells.[key]
                cells.Remove key |> ignore
            sweepBy bands freeBands
            sweepBy rowNodes freeRows
            sweepBy columnNodes freeColumns
            setCss tail (sprintf "left:%.2fpx;top:0;height:%.2fpx;width:%.2fpx" (rowHeaderWidth + cols.[colCount] - originX) headerHeight tailWidth)
            drawOverlays originX originY top
            match editing with
            | Some edit ->
                let row = source.rowIndex edit.RowId
                let col = Array.init colCount source.columnId |> Array.tryFindIndex (fun id -> id = edit.ColId)
                match col with
                | Some col when row >= 0 ->
                    let inFrozen = col < frozen
                    let parent = if inFrozen then frozenPane else content
                    if not (isIn edit.Holder parent) then append parent edit.Holder
                    setCss edit.Holder (sprintf "left:%.2fpx;top:%.2fpx;width:%.2fpx;min-height:%.2fpx" (rowHeaderWidth + cols.[col] - (if inFrozen then 0.0 else originX)) (headerHeight + rows.[row] - originY) widths.[col] rowHeight)
                | _ -> ()
            | None -> ()
            source.rowsShown (r0, r1)

    let scheduleRender () =
        if not renderScheduled then
            renderScheduled <- true
            onFrame (fun () ->
                renderScheduled <- false
                render ())

    let reveal (row: int) (col: int) =
        if row >= 0 && row < rowCount then
            let current = scrollY.Position
            let wanted = Axis.revealScroll rows 0 row current (roomY ())
            if wanted <> current then scrollY.Position <- max 0.0 wanted
        if col >= frozen && col < colCount then
            let current = scrollX.Position
            let wanted = Axis.revealScroll cols frozen col current (roomX ())
            if wanted <> current then scrollX.Position <- max 0.0 wanted

    let tellSelection () =
        let struct (r0, c0, r1, c1) = bounds ()
        selectedRows <- if rowCount = 0 then [||] else Array.init (r1 - r0 + 1) (fun i -> source.rowId (r0 + i))
        selectedCols <- if colCount = 0 then [||] else Array.init (c1 - c0 + 1) (fun i -> source.columnId (c0 + i))
        source.selectionChanged (this.Selection())

    let select (row: int) (col: int) (extendTo: bool) (show: bool) =
        if rowCount > 0 && colCount > 0 then
            let row = max 0 (min (rowCount - 1) row)
            let col = max 0 (min (colCount - 1) col)
            hasSelection <- true
            if extendTo then setBlock activeRow activeCol row col else setBlock row col row col
            if show then reveal row col
            tellSelection ()
            render ()

    let changeOf (rowId: string) (columnId: string) (rest: (string * obj) list) = createObj ([ "rowId" ==> rowId; "columnId" ==> columnId ] @ rest)

    let isEditable (rowId: string) (columnId: string) = not (missing rowId) && source.editorKind (rowId, columnId) <> "none"

    let walk (deltaRow: int) (deltaCol: int) =
        let struct (top, left, bottom, right) = bounds ()
        if top = bottom && left = right then
            let row = Movement.step rowCount canStand activeRow deltaRow
            let col = Movement.step colCount (fun _ -> true) activeCol deltaCol
            select row col false true
        else
            let mutable row, col = activeRow, activeCol
            let mutable tries = 0
            let mutable found = false
            while not found && tries <= bottom - top do
                let struct (r, c) = Movement.nextInBlock top left bottom right row col deltaRow deltaCol
                row <- r
                col <- c
                tries <- tries + 1
                found <- canStand row
            activeRow <- row
            activeCol <- col
            reveal row col
            source.selectionChanged (this.Selection())
            render ()

    let closeEditor () =
        match editing with
        | Some edit ->
            editing <- None
            let hadFocus = contains edit.Holder (emitJsExpr () "document.activeElement")
            remove edit.Holder
            if hadFocus then focus content
        | None -> ()

    let finishWith (edit: Editing) (value: (string * obj) option) (key: string) =
        // (Once: closing the editor takes the focus from it, which finishes it too.)
        match editing with
        | Some current when same (box current) (box edit) ->
            closeEditor ()
            (match value with
             | Some entered -> source.change ([| changeOf edit.RowId edit.ColId [ entered ] |], "edit")
             | None -> ())
            match key with
            | "Enter" -> walk 1 0
            | "Tab" -> walk 0 1
            | "Shift+Tab" -> walk 0 -1
            | _ -> render ()
        | _ -> ()

    let commitEditor () = match editing with Some edit -> edit.Editor.commit () | None -> ()

    let startEditing (row: int) (col: int) (seed: string) =
        commitEditor ()
        let rowId = source.rowId row
        let columnId = source.columnId col
        if not (missing rowId) then
            let kind = source.editorKind (rowId, columnId)
            if kind = "toggle" then source.toggle (rowId, columnId)
            elif kind <> "none" then
                reveal row col
                let holder = createElement "div"
                setClass holder "rb-grid-editor"
                append content holder
                if kind = "custom" then
                    let mutable self : Editing option = None
                    let finish =
                        System.Action<obj, string>(fun value key ->
                            match self with
                            | Some edit -> finishWith edit (if emitJsExpr value "$0 === undefined" then None else Some ("value", value)) (if missing key then "" else key)
                            | None -> ())
                    let edit = { RowId = rowId; ColId = columnId; Holder = holder; Editor = Unchecked.defaultof<CellEditor> }
                    // Placed first: an editor measures and focuses itself as it opens.
                    editing <- Some edit
                    render ()
                    let edit = { edit with Editor = source.openEditor (holder, rowId, columnId, seed, finish) }
                    self <- Some edit
                    editing <- Some edit
                else
                    let before = source.editText (rowId, columnId)
                    let input = element "input" "rb-grid-input" holder
                    input?value <- (if missing seed then before else seed)
                    let mutable self : Editing option = None
                    let finish (save: bool) (key: string) =
                        let text : string = unbox input?value
                        match self with
                        | Some edit -> finishWith edit (if save && text <> before then Some ("text", box text) else None) key
                        | None -> ()
                    let editor =
                        { new CellEditor with
                            member _.commit() = finish true ""
                            member _.cancel() = finish false "" }
                    let edit = { RowId = rowId; ColId = columnId; Holder = holder; Editor = editor }
                    self <- Some edit
                    editing <- Some edit
                    listenRaw input "blur" (box (System.Action<obj>(fun _ -> finish true ""))) (box false)
                    listenRaw input "keydown" (box (System.Action<obj>(fun e ->
                        e?stopPropagation() |> ignore
                        if not (unbox<bool> e?isComposing) then
                            match unbox<string> e?key with
                            | "Enter" -> preventDefault e; finish true "Enter"
                            | "Tab" -> preventDefault e; finish true (if unbox e?shiftKey then "Shift+Tab" else "Tab")
                            | "Escape" -> preventDefault e; finish false ""
                            | _ -> ()))) (box false)
                    render ()
                    focus input
                    if missing seed then input?select() |> ignore

    /// The records and columns selected, without bands and rows that are not loaded.
    let block () =
        let struct (top, left, bottom, right) = bounds ()
        let rows = [| for row in top .. bottom do
                        let id = source.rowId row
                        if not (missing id) then yield id |]
        rows, [| for col in left .. right -> source.columnId col |]

    let clearBlock () =
        let rows, columns = block ()
        let changes = [| for row in rows do for column in columns do if isEditable row column then yield changeOf row column [ "value" ==> null ] |]
        if changes.Length > 0 then source.change (changes, "clear")

    let copy (e: obj) =
        let rows, columns = block ()
        if rows.Length > 0 then
            let text = rows |> Array.map (fun row -> columns |> Array.map (fun column -> source.copyText (row, column))) |> Clipboard.textOfRows
            copied <- Some (text, rows |> Array.map (fun row -> columns |> Array.map (fun column -> createObj [ "value" ==> source.value (row, column); "from" ==> column ])))
            e?clipboardData?setData("text/plain", text) |> ignore
            preventDefault e

    let paste (e: obj) =
        let text : string = unbox (e?clipboardData?getData("text/plain"))
        if text <> "" && rowCount >= 0 && colCount > 0 then
            preventDefault e
            // What was copied here is pasted as it is stored; anything else as text, read by the host.
            let cells : (string * obj) list array array =
                match copied with
                | Some (known, values) when known = text -> values |> Array.map (Array.map (fun cell -> [ "value" ==> cell?value; "from" ==> cell?from ]))
                | _ -> Clipboard.rowsOfText text |> Array.map (Array.map (fun text -> [ "text" ==> text ]))
            let height = cells.Length
            let width = cells |> Array.fold (fun most row -> max most row.Length) 0
            let struct (top, left, bottom, right) = bounds ()
            // A block that is a multiple of what is pasted is filled with it.
            let tall = if (bottom - top + 1) % height = 0 then bottom - top + 1 else height
            let wide = if (right - left + 1) % width = 0 then right - left + 1 else width
            let changes = ResizeArray<obj>()
            let mutable row = top
            let mutable added = 0
            for i = 0 to tall - 1 do
                while row < rowCount && source.isBand row do row <- row + 1
                let line = cells.[i % height]
                let rowId = if row < rowCount then source.rowId row else null
                for j = 0 to wide - 1 do
                    if left + j < colCount && j % width < line.Length then
                        let column = source.columnId (left + j)
                        if row >= rowCount then changes.Add(changeOf null column (line.[j % width] @ [ "newRow" ==> added ]))
                        elif isEditable rowId column then changes.Add(changeOf rowId column line.[j % width])
                if row >= rowCount then added <- added + 1
                row <- row + 1
            if changes.Count > 0 then source.change (changes.ToArray(), "paste")
            setBlock top left (max top (min (rowCount - 1) (row - 1))) (min (colCount - 1) (left + wide - 1))
            tellSelection ()
            render ()

    let fill (r0: int, c0: int, r1: int, c1: int) =
        let struct (top, left, bottom, right) = bounds ()
        let height, width = bottom - top + 1, right - left + 1
        let around (index: int) (start: int) (size: int) = start + (((index - start) % size) + size) % size
        let changes =
            [| for row in r0 .. r1 do
                for col in c0 .. c1 do
                    if row < top || row > bottom || col < left || col > right then
                        let rowId = source.rowId row
                        let from = source.rowId (around row top height)
                        let column = source.columnId col
                        let fromColumn = source.columnId (around col left width)
                        if isEditable rowId column && not (missing from) then
                            yield changeOf rowId column [ "value" ==> source.value (from, fromColumn); "from" ==> fromColumn ] |]
        if changes.Length > 0 then source.change (changes, "fill")
        setBlock r0 c0 r1 c1
        tellSelection ()
        render ()

    /// The row and column under the pointer, the nearest when it is outside the grid.
    let cellAt (e: obj) : struct (int * int) =
        let box = boxOf grid
        let x = max 0.0 (min (roomX () - 1.0) (unbox<float> e?clientX - unbox<float> box?left - rowHeaderWidth))
        let y = max 0.0 (min (roomY () - 1.0) (unbox<float> e?clientY - unbox<float> box?top - headerHeight))
        struct (Axis.indexAtOffset rows rowCount (y + scrollY.Position), Axis.indexAtOffset cols colCount (if x < cols.[frozen] then x else x + scrollX.Position))

    /// Follow the pointer until its button is up, scrolling while it is held at an edge.
    let drag (start: obj) (move: obj -> unit) (finish: unit -> unit) =
        stopDrag ()
        let mutable last = start
        let onMove = box (System.Action<obj>(fun e -> last <- e; move e))
        let timer =
            everyTick (fun () ->
                let box = boxOf grid
                let past (at: float) (low: float) (high: float) = if at < low then at - low elif at > high then at - high else 0.0
                let x, y : float * float = unbox last?clientX, unbox last?clientY
                let dx = past x (unbox box?left + rowHeaderWidth) (unbox box?right - 4.0)
                let dy = past y (unbox box?top + headerHeight) (unbox box?bottom - 4.0)
                if (dx <> 0.0 || dy <> 0.0) && not (same last start) then
                    if dx <> 0.0 then scrollX.Position <- scrollX.Position + dx + 10.0 * float (sign dx)
                    if dy <> 0.0 then scrollY.Position <- scrollY.Position + dy + 10.0 * float (sign dy)
                    move last)
        let document : obj = emitJsExpr () "document"
        let mutable onUp : obj = null
        let stop () =
            stopTick timer
            unlistenRaw document "mousemove" onMove (box false)
            unlistenRaw document "mouseup" onUp (box false)
            stopDrag <- ignore
        onUp <- box (System.Action<obj>(fun _ -> stop (); finish ()))
        listenRaw document "mousemove" onMove (box false)
        listenRaw document "mouseup" onUp (box false)
        stopDrag <- stop

    let headerColumn (target: Element) =
        let header = closest target ".rb-grid-column"
        if missing header then -1
        else
            let mutable found = -1
            for entry in columnNodes do
                if same entry.Value.Element header then found <- entry.Key
            found
    let headerRow (target: Element) =
        let header = closest target ".rb-grid-row"
        if missing header then -1
        else
            let mutable found = -1
            for entry in rowNodes do
                if same entry.Value.Element header then found <- entry.Key
            found

    let selectColumns (from: int) (toCol: int) =
        hasSelection <- true
        setBlock (max 0 (Movement.step rowCount canStand -1 1)) from (max 0 (rowCount - 1)) toCol
        tellSelection ()
        render ()
    let selectRows (from: int) (toRow: int) =
        hasSelection <- true
        setBlock from 0 toRow (colCount - 1)
        tellSelection ()
        render ()

    let onMouseDown (e: obj) =
        let target = e?target
        let left = unbox<int> e?button = 0
        let extend = unbox<bool> e?shiftKey
        if not (missing (closest target ".rb-grid-editor")) then ()
        elif not left then ()
        elif not (missing (closest target "[data-grid-action]")) then commitEditor ()
        elif not (missing (closest target ".rb-grid-resize")) then
            preventDefault e
            let col = headerColumn target
            if col >= 0 then
                let id = source.columnId col
                let from, width : float * float = unbox e?clientX, widths.[col]
                drag e (fun e ->
                            widths.[col] <- max 48.0 (width + unbox<float> e?clientX - from)
                            cols <- Axis.offsetsOf widths
                            scrollX.Extent <- rowHeaderWidth + cols.[colCount] + tailWidth
                            setStyle content "width" (string scrollX.LaidOut + "px")
                            render ())
                       (fun () -> if widths.[col] <> width then source.columnResized (id, widths.[col]))
        elif not (missing (closest target ".rb-grid-fill")) then
            preventDefault e
            let struct (top, left, bottom, right) = bounds ()
            drag e (fun e ->
                        let struct (row, col) = cellAt e
                        let down = max (row - bottom) (top - row)
                        let across = max (col - right) (left - col)
                        filling <-
                            if down <= 0 && across <= 0 then None
                            elif down >= across then Some (min row top, left, max row bottom, right)
                            else Some (top, min col left, bottom, max col right)
                        render ())
                   (fun () ->
                        match filling with
                        | Some block ->
                            filling <- None
                            fill block
                        | None -> ())
        else
            preventDefault e
            commitEditor ()
            focus content
            let column = headerColumn target
            let row = headerRow target
            if column >= 0 then
                let from = if extend && hasSelection then activeCol else column
                selectColumns from column
                drag e (fun e -> let struct (_, col) = cellAt e in if col <> extentCol then selectColumns from col) ignore
            elif row >= 0 then
                let from = if extend && hasSelection then activeRow else row
                selectRows from row
                drag e (fun e -> let struct (row, _) = cellAt e in if row <> extentRow then selectRows from row) ignore
            elif not (missing (closest target ".rb-grid-cell")) then
                let struct (row, col) = cellAt e
                select row col extend false
                drag e (fun e ->
                            let struct (row, col) = cellAt e
                            if row <> extentRow || col <> extentCol then select row col true false) ignore

    let onKeyDown (e: obj) =
        if editing.IsNone && rowCount > 0 && colCount > 0 && missing (closest e?target "[data-grid-action]") then
            let key : string = unbox e?key
            let shift = unbox<bool> e?shiftKey
            let go (row: int) (col: int) =
                preventDefault e
                select row col shift true
            let row, col = if shift then extentRow, extentCol else activeRow, activeCol
            let page = max 1 (int (roomY () / rowHeight) - 1)
            let vertical (delta: int) = go (Movement.step rowCount canStand row delta) col
            if isCommand e then
                match key.ToLowerInvariant() with
                | "z" -> preventDefault e; (if shift then source.redo () else source.undo ())
                | "y" -> preventDefault e; source.redo ()
                | "a" -> preventDefault e; selectRows (Movement.step rowCount canStand -1 1) (rowCount - 1)
                | "d" ->
                    preventDefault e
                    let struct (top, left, bottom, right) = bounds ()
                    if bottom > top then
                        setBlock top left top right
                        fill (top, left, bottom, right)
                | "arrowup" -> vertical -rowCount
                | "arrowdown" -> vertical rowCount
                | "arrowleft" -> go row 0
                | "arrowright" -> go row (colCount - 1)
                | "home" -> go (Movement.step rowCount canStand -1 1) 0
                | "end" -> go (rowCount - 1) (colCount - 1)
                | _ -> ()
            elif not (unbox<bool> e?altKey) then
                match key with
                | "ArrowUp" -> vertical -1
                | "ArrowDown" -> vertical 1
                | "ArrowLeft" -> go row (max 0 (col - 1))
                | "ArrowRight" -> go row (min (colCount - 1) (col + 1))
                | "PageUp" -> vertical -page
                | "PageDown" -> vertical page
                | "Home" -> go row 0
                | "End" -> go row (colCount - 1)
                | "Tab" -> preventDefault e; walk 0 (if shift then -1 else 1)
                | "Enter" when shift -> preventDefault e; walk -1 0
                | "Enter" | "F2" -> preventDefault e; startEditing activeRow activeCol null
                | "Escape" -> preventDefault e; select activeRow activeCol false false
                | "Delete" | "Backspace" -> preventDefault e; clearBlock ()
                | " " ->
                    preventDefault e
                    let id = source.rowId activeRow
                    if not (missing id) then source.openRow id
                | _ when key.Length = 1 ->
                    let id = source.rowId activeRow
                    if not (missing id) && source.editorKind (id, source.columnId activeCol) <> "toggle" then
                        preventDefault e
                        startEditing activeRow activeCol key
                | _ -> ()

    do
        listenWith grid "scroll" (createObj [ "passive" ==> true ]) (fun _ -> scheduleRender ())
        listen content "mousedown" onMouseDown
        listen content "keydown" onKeyDown
        listen content "dblclick" (fun e ->
            if not (missing (closest e?target ".rb-grid-cell")) && missing (closest e?target "[data-grid-action]") then
                let struct (row, col) = cellAt e
                startEditing row col null)
        listen content "copy" (fun e -> if editing.IsNone then copy e)
        listen content "cut" (fun e -> if editing.IsNone then copy e; clearBlock ())
        listen content "paste" (fun e -> if editing.IsNone then paste e)
        listen content "contextmenu" (fun e ->
            if missing (closest e?target ".rb-grid-editor") then
                let column, headed = headerColumn e?target, headerRow e?target
                let shown =
                    if column >= 0 then source.contextMenu (null, source.columnId column, unbox e?clientX, unbox e?clientY)
                    else
                        let struct (row, col) = if headed >= 0 then struct (headed, 0) else cellAt e
                        if rowCount = 0 || missing (source.rowId row) then false
                        else
                            let struct (top, left, bottom, right) = bounds ()
                            if row < top || row > bottom || (headed < 0 && (col < left || col > right)) then
                                (if headed >= 0 then selectRows row row else select row col false false)
                            source.contextMenu (source.rowId row, (if headed >= 0 then null else source.columnId col), unbox e?clientX, unbox e?clientY)
                if shown then preventDefault e)
        cleanups.Add(onResize grid scheduleRender)
        measure ()
        render ()

    /// What is selected: `{ rowIds, columnIds, rowId, columnId }`, the last two the active cell's.
    member _.Selection() : obj =
        if not hasSelection || rowCount = 0 || colCount = 0 then null
        else
            createObj [
                "rowIds" ==> (selectedRows |> Array.filter (fun id -> not (missing id)))
                "columnIds" ==> selectedCols
                "rowId" ==> source.rowId activeRow
                "columnId" ==> source.columnId activeCol
            ]

    /// The rows, columns or values changed: show them. The selection stays on its records.
    member _.Refresh() =
        if not disposed then
            let struct (oldTop, oldLeft, _, _) = bounds ()
            let known (ids: string array) (index: int) = if hasSelection && index >= 0 && index < ids.Length then ids.[index] else null
            let activeId = known selectedRows (activeRow - oldTop)
            let columnId = known selectedCols (activeCol - oldLeft)
            let offRow, offCol = anchorRow - activeRow, anchorCol - activeCol
            let toRow, toCol = extentRow - activeRow, extentCol - activeCol
            measure ()
            if hasSelection && rowCount > 0 && colCount > 0 then
                let row = if missing activeId then -1 else source.rowIndex activeId
                let col = Array.init colCount source.columnId |> Array.tryFindIndex (fun id -> id = columnId)
                activeRow <- (if row >= 0 then row else max 0 (min (rowCount - 1) activeRow))
                activeCol <- (match col with Some col -> col | None -> max 0 (min (colCount - 1) activeCol))
                anchorRow <- activeRow + offRow
                anchorCol <- activeCol + offCol
                extentRow <- activeRow + toRow
                extentCol <- activeCol + toCol
                // A block whose records are no longer together would act on others: only the active cell stays.
                let struct (top, left, bottom, right) = bounds ()
                let intact =
                    row >= 0 && col.IsSome && top >= 0 && left >= 0 && bottom < rowCount && right < colCount
                    && bottom - top + 1 = selectedRows.Length && right - left + 1 = selectedCols.Length
                    && Seq.forall (fun i -> source.rowId (top + i) = selectedRows.[i]) (seq { 0 .. selectedRows.Length - 1 })
                    && Seq.forall (fun i -> source.columnId (left + i) = selectedCols.[i]) (seq { 0 .. selectedCols.Length - 1 })
                if not intact then
                    setBlock activeRow activeCol activeRow activeCol
                    tellSelection ()
            elif hasSelection then
                setBlock 0 0 0 0
                hasSelection <- false
                tellSelection ()
            (match editing with
             | Some edit when source.rowIndex edit.RowId < 0 -> edit.Editor.cancel ()
             | _ -> ())
            render ()

    /// Draw every cell and header again (a column's look changed).
    member this.Redraw() =
        epoch <- epoch + 1
        empty corner
        source.drawCorner corner
        this.Refresh()

    /// Select a cell and bring it into view.
    member _.Select(rowId: string, columnId: string) =
        let row = source.rowIndex rowId
        let col = Array.init colCount source.columnId |> Array.tryFindIndex (fun id -> id = columnId)
        if row >= 0 then select row (defaultArg col 0) false true

    member _.Edit(rowId: string, columnId: string) =
        this.Select(rowId, columnId)
        if source.rowIndex rowId = activeRow && not (missing (source.rowId activeRow)) then startEditing activeRow activeCol null

    member _.Focus() = focus content

    member _.Dispose() =
        if not disposed then
            stopDrag ()
            commitEditor ()
            disposed <- true
            for cleanup in cleanups do cleanup ()
            remove grid

let createRecordGrid (host: Element) (source: GridSource) (rowHeight: float) (headerHeight: float) (rowHeaderWidth: float) : RecordGrid =
    RecordGrid(host, source, rowHeight, headerHeight, rowHeaderWidth)
