using System.Drawing;
using MaximizeToVirtualDesktop;

int assertions = 0;
void Check(bool condition, string name)
{
    assertions++;
    if (!condition) throw new InvalidOperationException(name);
}

var area = new Rectangle(-1200, 32, 1200, 900);
SnapWindow Tile(int handle, int x, int y, int width, int height) =>
    new(handle, new Rectangle(area.Left + x, area.Top + y, width, height));
SnapWindow[] Find(SnapWindow[] frames, int anchor = 1, int limit = 6, int tolerance = 3) =>
    SnapLayoutMatcher.Find(area, frames, anchor, limit, tolerance);

var left = Tile(1, 0, 0, 600, 900);
var right = Tile(2, 600, 0, 600, 900);
var topRight = Tile(3, 600, 0, 600, 450);
var bottomRight = Tile(4, 600, 450, 600, 450);
var full = Tile(5, 0, 0, 1200, 900);
SnapWindow[][] layouts =
[
    [left, right],
    [Tile(1, 0, 0, 793, 900), Tile(2, 793, 0, 407, 900)],
    [Tile(1, 0, 0, 1200, 300), Tile(2, 0, 300, 1200, 600)],
    [bottomRight, left, topRight],
    [Tile(1, 0, 0, 600, 450), Tile(2, 0, 450, 600, 450), topRight, bottomRight],
    [Tile(1, 0, 0, 800, 300), Tile(2, 800, 0, 400, 600), Tile(3, 400, 600, 800, 300),
        Tile(4, 0, 300, 400, 600), Tile(5, 400, 300, 400, 300)],
    [Tile(1, 0, 0, 400, 450), Tile(2, 400, 0, 400, 450), Tile(3, 800, 0, 400, 450),
        Tile(4, 0, 450, 400, 450), Tile(5, 400, 450, 400, 450), Tile(6, 800, 450, 400, 450)]
];
foreach (var layout in layouts)
{
    foreach (var tile in layout)
        Check(Find(layout, (int)tile.Hwnd, layout.Length, 0).SequenceEqual(layout),
            $"Complete {layout.Length}-window layout anchored at {tile.Hwnd} keeps Z order");
    Check(Find(layout, limit: layout.Length - 1).Length == 0, "Respect the configured window limit");
    foreach (var tile in layout)
        Check(Find(layout.Except([tile]).ToArray()).Length == 0, $"Missing tile {tile.Hwnd}");
}

Check(Find([full, left, right], anchor: 5).Length == 0, "A single full-size window is not a group");
Check(Find([left, right], anchor: 99).Length == 0, "Anchor must participate");
Check(Find([left, right with { Hwnd = 1 }]).Length == 0, "One handle cannot occupy two slots");
Check(Find([left, right, full]).SequenceEqual([left, right]), "Ignore the background");
Check(Find([left, topRight, bottomRight, right]).SequenceEqual([left, topRight, bottomRight]),
    "Prefer the visible windows to a simpler pair underneath");
Check(Find([left, topRight, right, bottomRight]).Length == 0, "Reject partially occluded tiles");
Check(Find([left, right, right with { Hwnd = 8 }], anchor: 8).Length == 0, "Hidden anchor");
Check(Find([left, topRight, right with { Hwnd = 0 }, bottomRight]).Length == 0, "Ineligible blocker");
Check(Find([left, left with { Hwnd = 0 }, right]).Length == 2, "A hidden blocker does not matter");
Check(Find([left, Tile(7, 1200, 0, 900, 900), right]).Length == 2, "Ignore another monitor");
Check(Find([left, Tile(2, 600, 0, 604, 900)]).Length == 0, "Reject a monitor-spanning tile");
Check(Find([Tile(1, -3, 3, 603, 900), Tile(2, 603, 0, 594, 897)]).Length == 2,
    "Allow small frame offsets and thin seams at the tolerance boundary");
Check(Find([left, Tile(2, 597, 0, 603, 900)]).Length == 2, "Allow a thin overlap");
Check(Find([left, Tile(2, 596, 0, 604, 900)]).Length == 0, "Reject excess overlap");
Check(Find([left, Tile(2, 604, 0, 596, 900)]).Length == 0, "Reject an interior gap");
Check(Find([left, topRight, Tile(4, 600, 454, 600, 446)]).Length == 0, "Reject a local horizontal gap");
Check(Find([left, topRight, Tile(4, 604, 450, 596, 450)]).Length == 0, "Reject a local vertical gap");
Check(Find([left, Tile(2, 600, 0, 600, 896)]).Length == 0, "Reject an outer gap");
Check(Find(Enumerable.Range(1, 8).Select(i => Tile(i, (i - 1) * 150, 0, 150, 900)).ToArray(),
    limit: 8).Length == 0, "Cap the group size even for an invalid setting");
Console.WriteLine($"PASS: {assertions} snap layout assertions (no Win32 or COM calls).");
