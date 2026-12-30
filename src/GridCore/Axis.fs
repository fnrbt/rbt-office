/// Where the rows (or columns) of a grid are.
module Rbt.GridCore.Axis

/// The offsets of the rows (or columns) of a sheet: `offsets.[i]` is where
/// row `i` starts - the sum of the sizes of the rows before it -, and
/// `offsets.[count]` where the sheet ends. Only the rows up to the last one
/// with a size of its own (or hidden by a filter) have an entry in memory;
/// every row past it has the default size, and its offset is worked out. A
/// sheet of 1 048 576 rows whose caret is in the last one costs what its
/// sized rows cost.
[<Sealed>]
type AxisOffsets(known: float array, count: int, size: float) =
    let last = known.Length - 1
    let lastOffset = known.[last]
    /// The offset of row `index` (0 .. count).
    member _.Item with get (index: int) : float = if index <= last then known.[index] else lastOffset + float (index - last) * size
    /// One more than the number of rows, as the array this stands for had it.
    member _.Length = count + 1
    member _.Count = count
    /// The offsets that are held in memory (the first `Known.Length - 1` rows).
    member _.Known = known
    /// The size of every row past the known ones.
    member _.DefaultSize = size
    member this.GetSlice(first: int option, last: int option) : float array =
        let first = defaultArg first 0
        let last = defaultArg last count
        Array.init (max 0 (last - first + 1)) (fun i -> this.[first + i])
    /// The first index in 0 .. count whose offset is not below `target`.
    member this.LowerBound(target: float) : int =
        let mutable lo = 0
        let mutable hi = count + 1
        while lo < hi do
            let mid = lo + ((hi - lo) / 2)
            if this.[mid] < target then lo <- mid + 1 else hi <- mid
        lo

/// Offsets of rows (columns) that each have their own size.
let offsetsOf (sizes: float array) : AxisOffsets =
    let prefix = Array.zeroCreate<float> (sizes.Length + 1)
    for i = 0 to sizes.Length - 1 do
        prefix.[i + 1] <- prefix.[i] + max 0.0 sizes.[i]
    AxisOffsets(prefix, sizes.Length, 0.0)

/// Offsets of `count` rows (columns) of one size.
let uniformOffsets (count: int) (size: float) : AxisOffsets = AxisOffsets([| 0.0 |], count, size)

/// The index whose span holds `offset`, clamped to the first / last index.
let indexAtOffset (prefix: AxisOffsets) count offset =
    let target = max 0.0 offset
    let mutable lo = 0
    let mutable hi = count
    while lo < hi do
        let mid = lo + ((hi - lo) / 2)
        if prefix.[mid + 1] <= target then lo <- mid + 1 else hi <- mid
    min lo (max 0 (count - 1))

/// The scrolled rows (columns) to draw, first and last: those in view and one
/// more on each side. `scroll` is how far the grid is scrolled, `room` the
/// size of the grid without its headers. (0, -1) when there are none.
let inView (prefix: AxisOffsets) (count: int) (frozen: int) (scroll: float) (room: float) : struct (int * int) =
    if count = 0 then struct (0, -1)
    else
        struct (max frozen (indexAtOffset prefix count (scroll + prefix.[frozen]) - 1),
                min (count - 1) (indexAtOffset prefix count (scroll + room) + 1))

/// Where to scroll so that a row (column) is in view: `current` when it is
/// already. Frozen ones cover the start of the scrolled area.
let revealScroll (prefix: AxisOffsets) (frozen: int) (index: int) (current: float) (room: float) : float =
    let covered = prefix.[frozen]
    let near = prefix.[index]
    let far = prefix.[index + 1]
    if near < current + covered then near - covered
    elif far > current + room then min (near - covered) (far - room)
    else current
