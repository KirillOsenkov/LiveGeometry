# The Catriona Agg library

`CatrionaAgg/` (2026-10-25; linked into `wwwroot/CatrionaAgg/`): Catriona Agg's geometry puzzles
redrawn as live drawings, at /CatrionaAgg (the gallery: search, arrange by date, year, topic,
shape or question) and /CatrionaAgg/<slug> (the puzzle full screen, her
question, links to Andrew Stacey's puzzle, techniques and solution pages on Mathforge Notes).
Two pages, played by the player (`/player/1/player.js`), no .NET: the gallery `index.html` and
`puzzle.html`, which reads the puzzle from its address (and says when it has no drawing of it).
They share `catriona.css`, `catriona.js` (each page runs its part) and `icons.svg` (the
icons, each drawn by `<use href="/CatrionaAgg/icons.svg#icon-back">`; the mark is the site's
`/logo.svg`, whose gradients an icon referenced from another file may not find), linked by name
(not cached for good: web.config serves them, the catalog, the drawings and the player with
`max-age=0, stale-while-revalidate=86400`, 2026-10-27, so a page load uses the copies it has
and revalidates them in the background, and a deployment reaches a returning reader one page
load late), so a page carries its markup alone. The head of each page preloads
`puzzles.json`, and the page written for a puzzle its drawing too, so that both are on their
way with the scripts instead of after them (two round trips fewer before the first drawing). Until 2026-10-25 both were one page with two views, the gallery kept behind the puzzle;
now a step from one to the other is a page load, and what carried over is kept for the tab
(`sessionStorage`): the gallery's arrangement (grouping, the one section shown alone, search,
order), which the puzzle's arrows step through (date order when there is none, or it leaves
the puzzle out), and the gallery's scroll, put back when "All puzzles" or Escape (a flag) or
Back brings the reader to it. The buttons under a grouping are filters (2026-10-25: with 440
puzzles, scrolling to a section in one long page wasn't enough): one shows its section alone
until it is pressed again or All is, and another grouping takes the filter off. The address of
the gallery says the arrangement too, and wins when it says one: a puzzle's tag is
`/CatrionaAgg?by=topic&only=circle-theorems` (the older `#group-circle-theorems` is read as
the same). Browser Back usually restores the
gallery from memory, tiles and all; otherwise the tiles draw again. A puzzle's Edit (the pencil
of the start page, inline for its gradient) opens the drawing in the editor in a new tab, handed
over as /web's Edit does (`LiveGeometry.Handoff` in `sessionStorage`): a tab opened by
`window.open` without `noopener` starts with a copy of the opener's storage, so the handoff is
set, the tab opened, and the handoff taken out of this tab again; a blocked new tab is this tab
going instead. The puzzles are hers and the catalogue his: both are credited on every view,
the solution is never on the page, only linked, and her original drawing is linked (Mathforge's
page shows it), never copied.
- **The catalog** is `puzzles.json`, written by `dotnet run tools/catriona.cs -- [--recent N]
  [--images <folder>]` from Mathforge's wiki sources (`/notes/source/<page>`): every puzzle of
  the year pages, the topics from "Puzzles by Topic" (or, for one newer than that page, its own
  techniques page), and for the drawn and the --recent ones the title, the question and the
  BlueSky thread (an older puzzle's page links her post on X instead, which we leave out on
  purpose: no links to Twitter). Pages are cached in the temp
  folder, so a rerun asks for nothing it has. Fields it doesn't write are kept. Rerun it after
  adding drawings: it marks the drawn ones (`drawing`, and `live` when the drawing has
  handles: the drag badge on the tile), and the gallery shows only those. (A "play" line per
  puzzle saying what to drag, under the question, and a "Drag the white points" pop-up over
  the drawing were tried and dropped, 2026-10-25: they added nothing.)
- **The drawings** are `drawings/<slug>.lgf`, written by `dotnet run
  tools/catrionadrawings.cs -- [slug ...]`, one function per puzzle (`[Puzzle("<slug>")]` on a
  function of the partial class `Puzzles`): the kit (`V`, `Lgf`) and the first 20 puzzles are
  in that file, the rest in `tools/catrionadrawings/<year>[-<part>].cs`, pulled in by
  `#:include catrionadrawings/*.cs` (an SDK new enough for `#:include` in file-based apps;
  10.0.3xx has it). All 440 puzzles of the year pages were drawn on 2026-10-25 ("circles in rhombii
  sequal" is a typo there: its page is "...sequel", which catriona.cs tries next). Two have no
  page of their own on Mathforge (drawn from their pictures): the catalog says `"page": false`,
  and the page shows no links to Mathforge. Their question, where her picture has one in
  print (two rectangles and a square ii), is written into `puzzles.json` by hand and kept by
  catriona.cs; without one the page, and the link preview `WriteGalleryIndex` writes, say it
  has no description. A puzzle Mathforge doesn't list yet (she posts on BlueSky first, Andrew's
  page comes later) is written into the catalog by hand, at its place by date, with no `name`
  (the name is Mathforge's page name): the page shows no Mathforge links then, and catriona.cs
  keeps the entry as it is until Mathforge lists the puzzle. Once it does under the same slug,
  the tool's entry takes over and the hand-written fields are carried over; under another
  name, rename the drawing to his slug and drop the hand-written entry. The slug and title are
  a guess at his naming, and the guesses tend to miss: of the first three (2026-11-07 to 21),
  none matched, since he names a puzzle by what it shows, not by the series it seems to
  continue ("Subdivided Hexagon V" was listed as "Three Triangles in a Hexagon II"; renamed
  2026-11-28). To check, read the year page's source (`/notes/source/Catriona+Agg%27s+puzzles+2026`),
  delete its cached copy, and rerun the tool: no `--refresh`, which fetches every page again.
  Each is her diagram as a
  construction over one or two handles (points on hidden segments or arcs that keep them in
  range) so that what the puzzle says holds while it is dragged - for an invariance puzzle the
  answer stays put. Hidden points by coordinates over the handles carry the geometry; a puzzle
  the conditions fix has no handle. Her colors (the averages of the originals' areas) in
  pencil or felt tip as she used them (`Lgf.Texture` per drawing, see "Textured fills" in
  styles.md; null for a gradient), outlines in ink with a light Dark override, text on a
  filled shape the same in both themes. Under the dark theme the fills are not hers: a scan
  of ink on white can't be darkened faithfully (its pale spots would be the dark paper), so
  each fill's `<Dark>` says `Texture="None"` and a gentle diagonal gradient in a tone of the
  same hue (`DarkTone`: lightness pulled toward the middle, chroma - not HSL saturation, which
  a pastel has as much of as a vivid color - raised for pastels and capped), an artistic
  liberty decided 2026-10-25. Colored lines, marks and labels are a light tint of their hue
  there (`DarkLine`), but those that mostly cross fills the dark theme leaves bright (yellow,
  orange, green) are given a deep color (`dark:` on `Line`/`Text`), since a light line
  vanishes on those; a colored text on a fill is deep in the same hue (`DarkOnShape`). Look
  at every drawing under the dark theme after changing one.
  Traps met: a point on an arc keeps its angle from the center as its parameter (absolute, not
  from the arc's start); a text attached to a point hides with the point, so a text hangs on a
  shown point in a style that draws nothing (`Anchor`); and nothing built on a handle may be
  `Locked` - a point counts as locked when anything built on it is, and the handle froze. An
  angle mark (`AngleArc`) draws a square at 90°, which tells the answer when it is 90°: such a
  mark is a plain arc (`ArcMark`). An `AngleArc`'s first dependency is the vertex, then the
  two sides. Check them all at once in the page's console (load, then
  sweep every handle and look for visible figures that don't exist).
  More traps, met drawing the 420: polygons and regions are drawn in a layer under circles,
  arcs, sectors and segments whatever their order, so an outline inked over arcs is `Inked`
  (a polygon at Z 1); a region nested in a region is fine, but a Union of two Difference
  regions took the player minutes, so the drawings keep regions flat or one level deep; one
  style name is one style (`IsNewStyle` throws when a `Line` reuses a `Fill`'s name);
  `Angle`'s radius and texts are in pixels while `ArcMark`, `SectorMark` and the scene are in
  units, so a big mark of hers is an `ArcMark` and texts are judged on the phone too; a
  hand-written formula parenthesizes what it interpolates (`/ ({e.X})`). Hidden shapes that
  only make up a region or bound a handle are a `Polygon`, `Circle` or `Region` with a null
  style; a handle free in two directions is `HandleIn` (a PointInRegion). Where her picture
  isn't to scale or her numbers fix a different shape, the drawing follows the numbers and its
  comment says so; where the statement leaves the figure free and the answer doesn't depend on
  it, that freedom is a handle.
- **Ruler and compass from now on** (2026-11-04). The generated drawings are coordinates and
  formulas because 440 of them had to be made at once; that is not how a drawing should be
  made from here on. A drawing touched or redone, and every new one, is constructed with the
  app's own tools the way a reader would construct it: points, segments, parallels and
  perpendiculars, circles, intersections, midpoints and bisectors, a point on a segment or
  circle as the handle. No `PointByCoordinates` with a formula, no `Number`, no generator
  function. The reasons: honesty, since kids are expected to build with these tools and the
  library should be built the same way; the step-by-step playback, which then shows a
  construction a reader can follow and repeat, and says nothing with a page of formulas; and
  the handles, which then slide between the special cases of the figure (a corner moving from
  one end of a side to the other, where the two ends are the two insights) instead of along a
  made-up track that stops short of them. The first drawing done this way is
  `four-squares-inside-a-rectangle.lgf`: the maintainer's own construction (the handle on a
  side, a circle of the side's radius cut by a parallel, perpendiculars and a parallel for the
  rectangle, an angle bisector and a circle of half a side to place the question mark) in the
  library's styles, written by hand, with a comment at its top saying what it does. Such a
  drawing is a file of its own, not a function: the tool leaves a slug it has no `[Puzzle]`
  function for alone, so a rerun over every puzzle doesn't overwrite it. The way to make one is
  to draw it in the app (or take the maintainer's drawing from a share link, `/s/<id>.lgf`),
  then give it the styles of this file's neighbors by hand: the `Handle` point style for the
  handle, every other point and helper line hidden, her fills and inks, the scene over the
  handle's whole range, no title or description labels.
- **The introduction** (2026-11-07) shows her book in the hero's right half (`book.jpg`, the
  cover at 585 x 898, 272 px tall, with an Amazon link under it, the way the Snacks page shows
  its two under the title; under the text where the hero is one column), 20 px from the text,
  whose column is as wide as the text itself (`fit-content(640px)`), and beside the book the
  newest puzzle with something to drag, alive: a plain player (`showHeroLive`, `heroPlayer`)
  on the page itself, no paper, no caption, no frame, its handles shown and draggable, the
  scene fitted into what the hero has left on the right (at least 300 px; hidden where the
  hero is one column). Until then that half was a card of the newest puzzle without its
  handles, drifting. **The cover's squares as
  a background** were tried the same day and taken out again, none of the placements being
  good enough; what was made is kept for another try. The pattern is four rings of twelve
  squares, one color per ring, the maintainer's own construction in the app
  (`docs/BookCover12Squares.lgf`, with its helper lines): a regular 12-gon, an equilateral
  triangle on each side, a square on each free side of the triangles, and each ring outward
  built on the corners of the one inside it; rigid. `docs/BookCoverSquares.lgf` is a copy with
  every point and helper hidden and the sides inked, which `dotnet run tools/previews.cs --
  <publish>/wwwroot --one docs/BookCoverSquares.lgf <out.png> 800` renders to a square,
  transparent 1600 px picture. The placements tried, all at 30% opacity or less: a square as
  tall as the hero centered on its open right half; the cover standing on the right at 320 px
  in front of a pattern 1.44 times the hero's height; the pattern pinned behind the whole page
  at the window's top right, or centered behind the text too; and the pattern continuing the
  cover's own, which needs the picture as a pseudo-element of the cover link, sized in
  percentages of the cover's box: center 25.77% across and 23.36% down the cover, side 228.9%
  of the cover's width (1.4909 times its height), turned 4.1° clockwise (`transform:
  translate(-50%, -50%) rotate(4.1deg)`, `isolation: isolate` on the link and `z-index: -1` on
  the pseudo-element). Those numbers came from a search over the cover picture for the
  center, scale and turn that lay the pattern's ink lines on the cover's dark lines best (the
  picture holds 284.2 drawing units across 1559 of its 1600 px; the cover 4.59 px per unit);
  the search, an overlay checker and the script that hides the helpers are outside the repo
  (`C:\temp\LiveGeometry\CoverFit`), as are the spiral of growing squares and the rings of
  diamonds tried before the maintainer's construction (`SquareSpiral`, `SquareRings` there).
- **Tiles** are pictures: each drawing is played once off screen without its handles and kept
  as a PNG (an object URL) that every tile of it shows, only near the view, the nearest first;
  the texts of every tile near the view are fetched at once, the drawing is one tile at a time
  (2026-10-27: before, each fetch waited for the previous draw, about 70 ms a tile warm);
  a theme change draws them again. Hovering a tile plays it and drifts its handles. A
  rearrangement glides the tiles to their new places (FLIP, tiles reused per puzzle).
- **Link previews**: the `WriteGalleryIndex` task writes `CatrionaAgg/<slug>.html` (`puzzle.html`
  with the puzzle's title, question, canonical address and `/CatrionaAgg/previews/<slug>.png`
  in the head, the title and question in the panel, there before the script fills in the
  rest) and the sitemap entries;
  `tools/previews.cs` renders those pictures and `previews/index.png`, a mosaic, for the
  gallery. web.config routes /CatrionaAgg to the gallery and /CatrionaAgg/<slug> to the
  puzzle's page, else to `puzzle.html`.
- **Embedding**: a puzzle plays on another page like a gallery drawing (see "The JavaScript
  player"): `data-src` takes the puzzle's own link, `https://livegeometry.com/CatrionaAgg/<slug>`,
  which the player turns into `/CatrionaAgg/drawings/<slug>.lgf`, served with CORS.
- **Working on it**: `.claude/launch.json` has "catriona-dev": `tools/serve.cs` over a publish
  of the browser head (`C:\temp\LiveGeometry\site\wwwroot`, the folder every dev server there
  serves since 2026-11-07) with
  `--overlay CatrionaAgg=CatrionaAgg --route CatrionaAgg=CatrionaAgg/puzzle.html --reload`
  (every puzzle's address gets the repo's `puzzle.html` itself, not the build's copy);
  `window.catrionaPlayer` is the puzzle's player.
