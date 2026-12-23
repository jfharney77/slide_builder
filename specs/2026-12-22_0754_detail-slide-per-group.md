# Add a detail slide for each top-level group

Idea: slide_builder-1222-2 (daily repo ideas, 2026-12-22). Approved by John on 2026-12-22.

## Critique

The one slide has to fit every L1 group, so tool names are 5 pt and agent names 6 pt. With names
longer than a few letters, tool circles cover the agents' labels, and neighbouring agents' tools can
land on each other. It works as an overview but can't be read from across a room.

## Current state

- `layout_slide()` places every group on one 10 x 7.5 inch slide at the sizes in the config.
- `save_slide()` writes one slide.
- An agent under two L1s, or a tool under two agents, is drawn once, in the last parent's group.

## Spec

1. After the overview, the deck gets one slide per L1 group, in L12A order. Its title is the L1 name,
   in a real title placeholder so it shows in PowerPoint's outline.
2. The slide holds that L1, its agents, and those agents' tools, with the same colours, lines and
   Harvey balls as the overview. An agent under two L1s appears on both groups' slides, and a tool
   used in two groups appears on both.
3. **No overlaps.** Agents orbit the L1 and tools orbit their agent, starting at the configured
   distances. Each orbit then grows until no circle, label or Harvey ball touches one belonging to
   another circle, going by the same label size estimate as the off-slide check.
4. **Fills the slide.** The finished group is scaled as a whole (circles, fonts, distances, labels,
   Harvey balls) to fit the space under the title, up to `max_scale` times the config's sizes. A
   group too big for that space is scaled down, so a detail slide never runs off the edge.
5. **Clear lines.** Each orbit can start at the top, at the side, or straddling the top. All nine
   combinations are tried. Of those at least 80% as large as the largest, the one whose lines run
   behind the fewest other circles wins, then the fewest labels crossed, then the largest. The
   overview's arrangement wins a tie. Some crossings can remain, for example with a tool that agents
   on opposite sides share.
6. Config: a `detail_slides` section with `enabled`, `max_scale` (2.5) and `title_font_size` (24).
   It is on in the shipped config. A config without the section still gives one slide.
7. Lines on these slides are glued to their circles, like the overview's.
8. The PNG preview still shows the overview only.
9. Text inside a detail circle has no inner margin, so `Ref` stays on one line.

Detail slides always use the orbit arrangement, even when the config puts agents or tools in rows on
the overview. The overview itself is unchanged.

The placing code goes in `src/detail.py`, which works in plain positions and doesn't draw.

## Acceptance

- The sample gives four slides: the overview, then Personalization, Knowledge and Escalation.
- With `detail_slides` off or missing, there is one slide.
- For groups with long names and several tools per agent, nothing overlaps and nothing crosses an
  edge or the title.
- A 12-agent group with 6 tools each fits on its slide.
- `--strict` still writes nothing when there is a warning, detail slides included.
