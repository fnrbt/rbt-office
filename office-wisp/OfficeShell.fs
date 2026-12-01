module Wisp.OfficeShell

// Render the shared Office specs with the retained classic Tk controls.
open System
open System.Globalization
open System.Collections.Generic
open Rbt.Renderer
open Wisp.Reactive
open Wisp.Layout
open Rbt.Office.Ui

module Tk = Wisp.Tk86Controls
module Forms = Wisp.Tk86Forms
module Menus = Wisp.Tk86Menus
module Surface = Wisp.Tk86Surfaces
module Editors = Wisp.Tk86Editors

type ShellState =
    { OpenMenu: Signal<int>
      Dialog: RefSignal<DialogSpec option>
      ActiveTab: Signal<int>
      Fields: Dictionary<string, Signal<string>> }

let create () : ShellState =
    { OpenMenu = signal -1; Dialog = refSignal None; ActiveTab = signal 0; Fields = Dictionary() }

let openDialog (st: ShellState) (spec: DialogSpec) =
    batch (fun () ->
        st.Fields.Clear()
        st.ActiveTab.Value <- 0
        for f in spec.Fields do st.Fields[f.Id] <- signal f.Initial
        for _, fields in spec.Tabs do
            for f in fields do st.Fields[f.Id] <- signal f.Initial
        st.Dialog.Value <- Some spec)

let closeDialog (st: ShellState) =
    // The Tk shell disposes the panel and restores its saved focus.
    st.Dialog.Value <- None

let private currentMap (st: ShellState) =
    st.Fields |> Seq.map (fun kv -> kv.Key, kv.Value.Value) |> Map.ofSeq

let private enabled () = false // Tk takes a "disabled" predicate.
let private invariant = CultureInfo.InvariantCulture
let private number (s: string) =
    match Decimal.TryParse(s, NumberStyles.Float, invariant) with
    | true, v -> Some v
    | _ -> None
let private rgb (s: string) =
    if isNull s || not (s.StartsWith '#') then 0xffffff else
    match Int32.TryParse(s.AsSpan(1), NumberStyles.HexNumber, invariant) with
    | true, n -> n &&& 0xffffff
    | _ -> 0xffffff
let private colorControl get set =
    Forms.colorChooser (get >> rgb) enabled (sprintf "#%06X" >> set)

// Tk entries and checkbuttons edit signals; Office owns the authoritative value
// (including normalization and edits made by other controls).
let private bound get change =
    let value = signal (untrack get)
    let mutable previous = value.Peek()
    let sync v =
        previous <- v
        value.Value <- v
    effect (fun () -> sync (get ())) |> ignore
    effect (fun () ->
        let v = value.Value
        if v <> previous then
            untrack (fun () -> change v; sync (get ()))) |> ignore
    value

let private label s = Surface.label (fun () -> s)
let private choices (options: ChoiceSpec list) : Forms.Choice array =
    options |> List.map (fun o -> { Forms.Value = o.Value; Forms.Label = o.Label; Forms.Enabled = o.IsEnabled }) |> List.toArray

let private numeric columns lo hi get changed =
    let minimum = lo |> Option.bind number |> Option.defaultValue Decimal.MinValue
    let maximum = hi |> Option.bind number |> Option.defaultValue Decimal.MaxValue
    Forms.spinbox columns minimum maximum 1M
        (fun () -> get () |> number |> Option.defaultValue (max minimum (min maximum 0M)))
        enabled (fun n -> changed (n.ToString(invariant)))

let private toMenu (m: MenuSpec) =
    let item (it: MenuItemSpec) =
        // Office shortcuts are hints; dispatch belongs to the active editor.
        let hint text : Menus.Shortcut =
            { Text = text; KeySym = UInt32.MaxValue; Shift = false; Ctrl = false; Alt = false }
        let l = { Menus.label it.Label with Enabled = defaultArg it.IsEnabled (fun () -> true); Shortcut = Option.map hint it.Shortcut }
        match it.IsChecked with
        | None -> Menus.Command(l, it.Action)
        | Some get ->
            let checked' = signal (get ())
            effect (fun () -> checked'.Value <- get ()) |> ignore
            Menus.Check(l, checked', fun _ -> it.Action (); checked'.Value <- get ())
    Menus.menu { Menus.label m.Label with Underline = Some 0 } (List.map item m.Items)

// Office toolbars and action rows can be wider than a tiled wm2 window. Keep
// every control at its Tk requested size and wrap instead of clipping commands.
let private flow gap (children: Element list) =
    let row = rowA MStart CCenter gap children
    row.LayoutFn <- fun e c ->
        let mutable x, y, lineH, width, first = 0., 0., 0., 0., 0
        let finishLine last =
            for j = first to last do
                let child = e.Children[j]
                child.Y <- y + floor ((lineH - child.Size.H) / 2.)
        for i = 0 to e.Children.Count - 1 do
            let child = e.Children[i]
            child.Layout(BoxConstraints.loose c.MaxW c.MaxH)
            if i > first && x + child.Size.W > c.MaxW then
                finishLine (i-1)
                y <- y + lineH + gap
                first <- i
                x <- 0.
                lineH <- 0.
            child.X <- x
            x <- x + child.Size.W
            width <- max width x
            x <- x + gap
            lineH <- max lineH child.Size.H
        finishLine (e.Children.Count-1)
        e.Size <- BoxConstraints.constrain c { W = width; H = y + lineH }
    row

let private beforePress action (el: Element) =
    let original = el.OnPointer
    el.OnPointer <- Some(fun kind x y ->
        if kind = Down then action ()
        original |> Option.iter (fun f -> f kind x y))
    el

let private toolbarView overlays hint (rows: ToolbarRowSpec list) =
    let control = function
        | ToolbarButton b ->
            let disabled () = b.IsEnabled |> Option.exists (fun f -> not (f ()))
            let button =
                match b.IsActive with
                | None -> Tk.button (fun () -> b.Label) disabled b.Action
                | Some get ->
                    let active = bound get (fun _ -> b.Action ())
                    Tk.checkbutton (fun () -> b.Label) disabled active
            let el = button.Element |> beforePress (fun () -> if not (disabled ()) then Focus.blur ())
            match b.Tooltip with
            | Some message -> Surface.statusHint hint message el
            | None -> el
        | ToolbarSelect s ->
            let options = (fun () -> choices (s.Options ()))
            let columns = options () |> Array.fold (fun w o -> max w o.Label.Length) 1 |> min 16
            (Forms.select overlays columns options s.Value enabled s.Action).Element
        | ToolbarInput i ->
            match i.Kind with
            | ColorInput -> (colorControl i.Value i.Action).Element
            | NumberInput -> (numeric 4 i.Min i.Max i.Value i.Action).Control.Element
            | TextInput -> (Tk.entry 12 (bound i.Value i.Action) enabled).Control.Element
        | ToolbarSeparator -> Menus.toolbarSeparator ()
    columnA MStart CStretch 0.
        [ for r in rows -> Menus.toolbar [ flow 3. (List.map control r.Controls) ] ]

let toolbar rows : Element =
    anchoredOverlayHost (fun overlays -> toolbarView overlays (signal "") rows)

let private clipboard : Editors.TextClipboard =
    { Read = fun () -> Wisp.OfficeClipboard.readText () |> Result.toOption |> Option.map (fun v -> v.Text)
      Write = fun s -> Wisp.OfficeClipboard.writeText s |> ignore }

// Limit a readout by pixel width, not character count; preserve line breaks in
// previews such as pivot results and macro output.
let private wrapped width (get: unit -> string) =
    Surface.label (fun () ->
        let s = get ()
        if Wisp.Tk86Raster.textWidth s <= width then s else
        let lines = ResizeArray<string>()
        for line in s.ReplaceLineEndings("\n").Split('\n') do
            let mutable start, i, advance, lastSpace = 0, 0, 0, -1
            while i < line.Length do
                let scalar = if Char.IsSurrogatePair(line, i) then Char.ConvertToUtf32(line, i) else int line[i]
                let glyph = Wisp.Tk86Raster.glyphWidth scalar
                if i > start && advance + glyph > width then
                    let stop = if lastSpace > start then lastSpace else i
                    lines.Add(line.Substring(start, stop - start))
                    start <- if stop = i then i else stop + 1
                    i <- start
                    advance <- 0
                    lastSpace <- -1
                else
                    if Char.IsWhiteSpace(line, i) then lastSpace <- i
                    advance <- advance + glyph
                    i <- i + (if scalar > 65535 then 2 else 1)
            lines.Add(line.Substring start)
        String.Join("\n", lines))

let private dialogPanel overlays (st: ShellState) (spec: DialogSpec) =
    let revision = signal 0
    let valid = ResizeArray<unit -> bool>()
    let primary () = spec.Buttons |> List.tryFind (fun b -> b.IsPrimary)
    let disabled (b: DialogButton) = b.IsPrimary && valid.Exists(fun f -> not (f ()))
    let invoke b =
        if not (disabled b) then
            let close = b.Action (currentMap st)
            // Actions may open a different dialog (e.g. drill into a manager).
            match st.Dialog.Peek() with
            | Some current when obj.ReferenceEquals(current, spec) ->
                if close then closeDialog st else revision.Update ((+) 1)
            | _ -> ()
    let rec hasFocus (el: Element) =
        (el.TabFocus |> Option.exists (fun (id,_) -> id = Focus.currentId.Peek())) || el.Children.Exists hasFocus
    let enter action (control: Tk.Control) =
        let el = control.Element
        let previous = el.OnPreviewKeyDown
        el.OnPreviewKeyDown <- Some(fun k sym shift ctrl alt ->
            if previous |> Option.exists (fun f -> f k sym shift ctrl alt) then true
            elif (sym = 0xff0du || sym = 0xff8du) && not (shift || ctrl || alt)
                 && hasFocus el then
                action (); true
            else false)
        el
    let submit () = primary () |> Option.iter invoke
    let renderField (f: DialogField) =
        let sg = st.Fields[f.Id]
        let change update v =
            match update with
            | None -> sg.Value <- v
            | Some update ->
                let values = update (currentMap st) v
                batch (fun () ->
                    for KeyValue(id, text) in values do
                        match st.Fields.TryGetValue id with
                        | true, field -> field.Value <- text
                        | _ -> ())
        let labeled control =
            if String.IsNullOrEmpty f.Label then control
            else rowA MStart CCenter 8.
                    [ fixedWidth 156. (row [wrapped 150 (fun () -> f.Label)]); expanded 1 control ]
        let placeholder ph (el: Element) =
            if String.IsNullOrEmpty ph then el else
            let paint = el.PaintFn
            let font = Font.regular ()
            let glyphs = lazy (Text.layout font 12. ph)
            el.PaintFn <- fun e x y ->
                let cmds = paint e x y
                if sg.Peek() <> "" || (el.TabFocus |> Option.exists (fun (id,_) -> id = Focus.currentId.Peek())) then cmds
                else cmds @ [DrawGlyphs(vec2 (x+5.) (y+4.+Text.ascender font 12.), glyphs.Value, Solid (Color.rgb 112uy 112uy 112uy))]
            el
        let rec field kind update =
            let changed = change update
            let get () = sg.Value
            let editSignal () = if Option.isNone update then sg else bound get changed
            match kind with
            | DialogUpdatingField(inner, fn) -> field inner (Some fn)
            | DialogSectionHeader ->
                Surface.frame Surface.Raised (label f.Label)
            | DialogStatusField -> labeled (wrapped 350 get)
            | DialogComputedField compute ->
                labeled (wrapped 350 (fun () -> revision.Value |> ignore; compute (currentMap st)))
            | DialogTextField ph ->
                let entry = Editors.queryFieldWithClipboard clipboard 26 (editSignal ()) enabled (fun _ -> submit ()) (fun () -> closeDialog st)
                labeled (placeholder ph entry.Control.Element)
            | DialogTextAreaField(ph, lines) ->
                let editor = Editors.textEditorWithClipboard clipboard 26 (max 1 lines) (editSignal ()) enabled
                labeled (placeholder ph editor.Control.Element)
            | DialogNumberField(lo, hi) ->
                let spin = numeric 9 lo hi sg.Peek changed
                // Keep the string draft intact (including blank/mixed values)
                // while the user types, and expose it immediately to previews.
                effect (fun () -> spin.Draft.Value <- sg.Value) |> ignore
                effect (fun () ->
                    let draft = spin.Draft.Value
                    if draft <> sg.Peek() then untrack (fun () -> changed draft)) |> ignore
                valid.Add(fun () -> spin.Draft.Value = "" || spin.Valid ())
                labeled (row [enter submit spin.Control])
            | DialogCheckboxField ->
                let check = bound (fun () -> sg.Value = "true") (fun b -> changed (if b then "true" else "false"))
                Tk.checkbutton (fun () -> f.Label) enabled check |> enter submit
            | DialogSelectField opts ->
                let items = choices opts
                labeled (Forms.select overlays 20 (fun () -> items) get enabled changed).Element
            | DialogRadioField opts ->
                let radio (o: ChoiceSpec) =
                    (Forms.radio (fun () -> o.Label) o.Value get (fun () -> not o.IsEnabled) changed).Element
                labeled (columnA MStart CStart 2. (List.map radio opts))
            | DialogColorField -> labeled (colorControl get changed).Element
            | DialogSliderField(lo, hi) ->
                let scale = Forms.scale 150 lo hi (min 1. ((hi-lo)/100.))
                                (fun () -> get () |> number |> Option.map float |> Option.defaultValue lo)
                                enabled (sprintf "%g" >> changed)
                labeled (rowA MStart CCenter 5. [enter submit scale; Surface.label get])
        field f.Kind None
    let fields fs = columnA MStart CStretch 5. (List.map renderField fs)
    let body =
        if spec.Tabs.IsEmpty then fields spec.Fields else
        let pages : Editors.NotebookPage list =
            spec.Tabs |> List.mapi (fun i (title, fs) ->
                { Key = string i; Title = (fun () -> title); Closable = false
                  Build = fun () -> padding 6. (fields fs) })
        let tabs = Editors.notebook pages None
        effect (fun () -> tabs.Active() |> Option.iter (int >> fun i -> st.ActiveTab.Value <- i)) |> ignore
        tabs.Control.Element
    let header = Surface.frame Surface.Raised (padXY 8. 4. (columnA MStart CStart 2.
                    [ yield label spec.Title
                      match spec.Subtitle with Some s -> yield wrapped 510 (fun () -> s) | _ -> () ]))
    let buttons =
        [ for b in spec.Buttons ->
            let button = Tk.button (fun () -> b.Label) (fun () -> disabled b) (fun () -> invoke b)
            let el = enter (fun () -> invoke b) button
            if b.IsPrimary then Surface.frame Surface.Sunken el else el ]
    let footer = Menus.toolbar [flow 5. buttons]
    let body = padding 8. body
    let viewport = scrollView (signal 0.) body
    // Report the preferred height up the tree when a tab changes, a preview
    // grows or a color chooser expands. Only oversized forms need scrolling.
    viewport.SizedByParent <- false
    viewport.LayoutFn <- fun e c ->
        body.Layout { c with MinH = 0.; MaxH = 1.e7 }
        e.Size <- BoxConstraints.constrain c body.Size
    let card = column [header; viewport; footer]
    card.LayoutFn <- fun e c ->
        let w = min 560. c.MaxW
        let limits = { BoxConstraints.loose w c.MaxH with MinW = w }
        header.Layout limits
        footer.Layout limits
        viewport.Layout { limits with MaxH = max 0. (c.MaxH - header.Size.H - footer.Size.H) }
        viewport.Y <- header.Size.H
        footer.Y <- header.Size.H + viewport.Size.H
        e.Size <- { W = w; H = footer.Y + footer.Size.H }
    let panel : Menus.Panel =
        { Content = Surface.frame Surface.Flat card; FocusOrder = []
          OnAccept = None; OnDismiss = fun () -> closeDialog st }
    panel

let rec private focusFirst (el: Element) =
    (el.TabFocus |> Option.exists (fun (_, focus) -> focus ())) || el.Children.Exists focusFirst

let private compose st menus toolbars workspace =
    anchoredOverlayHost (fun overlays ->
        Menus.shell (List.map toMenu menus) (fun host ->
            let hint = signal ""
            effect (fun () ->
                match st.Dialog.Value with
                | Some spec ->
                    untrack (fun () ->
                        let mutable card = Unchecked.defaultof<Element>
                        host.ShowDialog(fun () ->
                            let panel = dialogPanel overlays st spec
                            card <- panel.Content
                            panel)
                        focusFirst card |> ignore)
                | None -> host.Dismiss ()) |> ignore
            columnA MStart CStretch 0.
                [ toolbarView overlays hint toolbars
                  expanded 1 workspace
                  show (fun () -> hint.Value <> "") (fun () ->
                      Menus.statusBar [{ Text = (fun () -> hint.Value); Width = None }]) ]))

/// A standalone preview uses the same modal, layout and control bindings as the apps.
let dialogPreview (_chromeSpec: ChromeSpec) (spec: DialogSpec) : Element =
    let st = create ()
    openDialog st spec
    compose st [] [] (background Surface.face (Element()))

let chrome (st: ShellState) (_title: string) (menus: MenuSpec list) (toolbars: ToolbarRowSpec list) (workspace: Element) : Element =
    compose st menus toolbars workspace
