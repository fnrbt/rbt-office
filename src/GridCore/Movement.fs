/// Moving the active cell of a grid.
module Rbt.GridCore.Movement

/// The index `delta` steps from `start`, counting only those that can be
/// stood on; the last one reached when there are not that many.
let step (count: int) (canStand: int -> bool) (start: int) (delta: int) : int =
    let mutable at = start
    if delta <> 0 then
        let direction = sign delta
        let mutable remaining = abs delta
        let mutable next = start + direction
        while remaining > 0 && next >= 0 && next < count do
            if canStand next then
                at <- next
                remaining <- remaining - 1
            next <- next + direction
    at

/// Enter / Tab in a selected block: the next cell down its columns (`deltaRow`)
/// or along its rows (`deltaCol`), round to the start after the last.
let nextInBlock (top: int) (left: int) (bottom: int) (right: int) (row: int) (col: int) (deltaRow: int) (deltaCol: int) : struct (int * int) =
    if deltaCol <> 0 then
        let col = col + sign deltaCol
        if col > right then struct ((if row >= bottom then top else row + 1), left)
        elif col < left then struct ((if row <= top then bottom else row - 1), right)
        else struct (row, col)
    else
        let row = row + sign deltaRow
        if row > bottom then struct (top, (if col >= right then left else col + 1))
        elif row < top then struct (bottom, (if col <= left then right else col - 1))
        else struct (row, col)
