# xTool Compatibility Mode

Options > xTool Compatibility Mode (Pad Maker and Tooling, `settings["xtool_mode"]`, off by default) writes every SVG so that xTool Studio's Smart nesting can take it. Added 2026-12-27.

Matt: "build a compatibility mode that the user can check in preferences so that we are outputting svgs from the padmaker that they can utilize with their Auto nesting so that they can have an equivalent of sorts to our automated scrap tracing, and nesting", for Tooling too, and "outputting files that are super easy for xtool users to utilize". The aim is that people with xTool lasers do not have to buy a Grbl laser to keep up. The app sends nothing to an xTool laser.

## What was measured in xTool Studio 1.12.9

With files from this app, an M2 selected, no laser connected. Learned by using the program only; its licence forbids taking it apart.

| What | Result |
|---|---|
| The normal SVG ("mm" on each number inside the viewBox) | Imports 3.78 times too big. Plain numbers import at size. |
| Grouping | Every import is one group. One Ungroup leaves each `<g>` inside it as one piece; groups inside those stay. |
| Engrave or cut | Filled shapes and `<text>` are set to Engrave. Lines are set to Score, one job for all of them, which the user switches to Cut. |
| The quickest way in | Import, Ungroup, Nest: after Ungroup everything is still selected and Nest is beside it in the top bar. It opens Smart nesting. |
| Smart nesting, as it opens (Auto-Ungroup off) | Moves each group whole. |
| Smart nesting with Auto-Ungroup on | Breaks groups up and keeps with an outline only what lies wholly inside it. A number touching its cut line was left behind. |
| Area to nest in | "Extract outline" (its camera) or "Draw area"; several areas at once, all filled in one go. A marked area stays until it is removed: a second nest filled the first scrap's area again. Its help names the M2, P3 and MetalFab for the camera outline. |
| More pads than fit | The rest go to the right of the area with a message, still switched on: the preview showed them being cut. It keeps no count like Scrap Mode. With their Output switched off they are listed as Ignored. |
| Order | xTool's help: engraving, then scoring, then cutting from the inside out. So holes come before outlines without help from the file. |
| Kerf offset (under Cut) | Its help: half the width of the cut, positive makes the part bigger and its holes smaller. So the number is half of what our Kerf Test gives, as in LightBurn. |
| A bed-sized import | Offers to scale it to fit. The Die Organizer standing up (230 x 330) is taller than an M2's bed. |

## What the mode writes

- Plain numbers, as `compatibility_mode` does.
- One `<g>` per pad, die, holder disc, ring or crescent, with everything that belongs to it. A labeled zone is one `<g>` holding its border, its label and its pads, so the block stays together.
- Everything engraved as a solid shape with no line (numbers, locator marks, zone borders, NOY, DESIGNED BY PHIL NOY), from the same outlines the filled G-code engraving uses. Everything cut as a line. An adhesive ring's number stays a line: it is cut, as always.
- A pad's number kept 0.5 mm from a round cut line (0.2 mm along the radius from a dart), moved toward the center only as far as needed, and made smaller only when it fits nowhere. The normal SVG allows the default leather number to come within about 0.1 mm of the edge; that was left alone.
- The Die Organizer on its side, 330 x 230 mm: a quarter turn of the same drawing, never a mirror.

The cut lines are exactly those of the unitless mode, G-code does not change, and with the mode off every file is byte for byte what it was (108 files compared before and after).

## Decisions

- **A tick in the Options menu, not in Sizing Rules.** It says which laser the shop has. In Sizing Rules it would be part of a preset, and loading a preset made before it would switch it off. It is not in `SIZING_PRESET_KEYS` and must not go there.
- **Groups and clear numbers both.** Groups serve Smart nesting as it opens; clear numbers serve Auto-Ungroup, which some people will tick. Either way every number stays with its pad.
- **Not a new nesting.** The pads are laid out on the sheet as always; xTool Studio lays them out again on the scrap. Labeled Zones and Scrap Mode go on working.
- **xTool's button names stay in English in every language**, in quotes, as its English shows them.
- **Pads for more scraps than one are xTool Studio's business** (Matt, 2026-12-27: "really the domain of an xtool user in the xtool program and we have very little to do with it that's fine"). The User Guide has one line on it, that leftover pads are still switched on and would be cut where they land; no box in the app says it.
- Rejected: outlines set to cut by color. xTool Studio gives all lines one job whatever their color.

Tests: `test_xtool_mode`.
