/// Scrolling an area that may be larger than a browser can lay out.
module Rbt.GridCore.ScrollView

open Fable.Core

type Element = obj

[<Emit("$0.scrollTop")>]
let private topOf (el: Element) : float = jsNative
[<Emit("$0.scrollTop = $1")>]
let private setTop (el: Element) (value: float) : unit = jsNative
[<Emit("$0.scrollLeft")>]
let private leftOf (el: Element) : float = jsNative
[<Emit("$0.scrollLeft = $1")>]
let private setLeft (el: Element) (value: float) : unit = jsNative
[<Emit("$0.clientWidth")>]
let private widthOf (el: Element) : float = jsNative
[<Emit("$0.clientHeight")>]
let private heightOf (el: Element) : float = jsNative

/// The unzoomed CSS extent and the zoomed physical extent both stay under
/// eight million pixels, below Chromium and Firefox layout-coordinate limits.
let physicalLimit = 8000000.0

/// One direction of the scrolled area. Positions are logical (unzoomed pixels
/// of the whole area); the scrollbar's are physical, and are the same but for
/// the zoom until the area is larger than the limit.
[<Sealed>]
type ScrollAxis(read: unit -> float, write: float -> unit, client: unit -> float) =
    let mutable extent = -1.0
    let mutable zoom = 1.0
    // A reveal can fall between physical pixels; keep its exact logical
    // position until the browser scrollbar is moved independently.
    let mutable anchorPhysical = -1.0
    let mutable anchorLogical = 0.0
    let limit () = physicalLimit / max 1.0 zoom
    let physicalMax () = max 0.0 (min extent (limit ()) * zoom - client ())
    let logicalMax () = max 0.0 (extent - client () / zoom)
    /// The size of the whole area.
    member _.Extent with get () = extent and set (value: float) = extent <- value
    member _.Zoom with get () = zoom and set (value: float) = zoom <- value
    /// The size the content element is given.
    member _.LaidOut = min extent (limit ())
    /// The area is larger than what can be laid out.
    member _.IsBounded = extent > limit ()
    member _.Position
        with get () : float =
            let physical = read ()
            if extent > limit () && physical = anchorPhysical then anchorLogical
            else
                anchorPhysical <- -1.0
                let most = physicalMax ()
                let logicalMost = logicalMax ()
                if most <= 0.0 then 0.0 else min logicalMost (max 0.0 (physical * logicalMost / most))
        and set (value: float) =
            let most = logicalMax ()
            let physicalMost = physicalMax ()
            write (if most <= 0.0 then 0.0 else min physicalMost (max 0.0 (value * physicalMost / most)))
            anchorPhysical <- read ()
            anchorLogical <- max 0.0 (min most value)
    /// What is taken off the logical place of something in the content, for a grid scrolled to `position`.
    member _.OriginAt(position: float) : float = if extent > limit () then position - read () / zoom else 0.0

let vertical (grid: unit -> Element) = ScrollAxis((fun () -> topOf (grid ())), (fun value -> setTop (grid ()) value), (fun () -> heightOf (grid ())))
let horizontal (grid: unit -> Element) = ScrollAxis((fun () -> leftOf (grid ())), (fun value -> setLeft (grid ()) value), (fun () -> widthOf (grid ())))
