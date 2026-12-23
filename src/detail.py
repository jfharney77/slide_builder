"""
Placing one L1 group on a slide of its own.

Works in plain positions and draws nothing. The group is laid out around (0, 0)
at the config's sizes: tools orbit their agent, then the agents, with their
tools, orbit the L1. Each orbit starts at its usual distance and grows until
nothing on it touches anything else. The whole group is then scaled to fill the
slide. best_group() tries a few ways of turning the orbits and keeps one that comes
out large, since a slide is wider than it is tall, with few lines running behind
another circle or through a label.

Sizes and positions are in EMU, like the rest of the code, but kept as floats
until the group has been scaled.
"""

import math
from typing import NamedTuple

import validate

ORBIT_GROWTH = 1.04     # step when an orbit is too tight
ROUNDING = 100          # EMU; a gap this much too small is not a clash


class Disc(NamedTuple):
    """A circle or a Harvey ball."""
    x: float
    y: float
    r: float

    def moved(self, dx, dy):
        return Disc(self.x + dx, self.y + dy, self.r)

    def bounds(self):
        return (self.x - self.r, self.y - self.r, self.x + self.r, self.y + self.r)


class Box(NamedTuple):
    """The text of a label."""
    left: float
    top: float
    right: float
    bottom: float

    def moved(self, dx, dy):
        return Box(self.left + dx, self.top + dy, self.right + dx, self.bottom + dy)

    def bounds(self):
        return tuple(self)


def _gap(a, b):
    """Distance between two parts; zero or less when they touch."""
    if isinstance(a, Disc) and isinstance(b, Disc):
        return math.hypot(a.x - b.x, a.y - b.y) - a.r - b.r
    if isinstance(a, Disc):
        a, b = b, a
    if isinstance(b, Disc):
        dx = max(a.left - b.x, 0, b.x - a.right)
        dy = max(a.top - b.y, 0, b.y - a.bottom)
        return math.hypot(dx, dy) - b.r
    dx = max(a.left - b.right, b.left - a.right)
    dy = max(a.top - b.bottom, b.top - a.bottom)
    return max(dx, dy)


def bounds(parts):
    """(left, top, right, bottom) around some parts."""
    edges = [p.bounds() for p in parts]
    return (min(e[0] for e in edges), min(e[1] for e in edges),
            max(e[2] for e in edges), max(e[3] for e in edges))


def clash(parts_a, parts_b, padding):
    """Whether anything in one list comes within padding of anything in the other."""
    if _gap(Box(*bounds(parts_a)), Box(*bounds(parts_b))) >= padding:
        return False  # quick answer for clusters that are well apart
    return any(_gap(a, b) < padding - ROUNDING for a in parts_a for b in parts_b)


def circle_parts(style, text, ball=None):
    """What a circle centred on (0, 0) takes up: itself, its label and its Harvey
    ball. ball is a (dx, dy, size) or None."""
    parts = [Disc(0, 0, style["size"] / 2)]
    label = validate.label_box(0, 0, style, text)
    if label is not None:
        parts.append(Box(*label))
    if ball is not None:
        parts.append(Disc(ball[0], ball[1], ball[2] / 2))
    return parts


def _start_angle(turn, n):
    """Where the first of n children goes, clockwise from 3 o'clock."""
    return {"top": -math.pi / 2,                      # like the overview
            "side": math.pi,
            "between": -math.pi / 2 + math.pi / n}[turn]  # straddling the top


TURNS = ("top", "side", "between")


def orbit(center_parts, children, distance, padding, turn="top"):
    """Spread children evenly on a circle around center_parts, clockwise, on the smallest orbit of at least `distance` where nothing
    touches. children is a list of part lists, each around (0, 0).
    Returns the (dx, dy) of each child."""
    n = len(children)
    start = _start_angle(turn, n)
    directions = [(math.cos(start + 2 * math.pi * j / n),
                   math.sin(start + 2 * math.pi * j / n)) for j in range(n)]
    while True:
        offsets = [(distance * c, distance * s) for c, s in directions]
        placed = [[p.moved(*offset) for p in parts]
                  for parts, offset in zip(children, offsets)]
        if not (any(clash(center_parts, child, padding) for child in placed) or
                any(clash(placed[i], placed[j], padding)
                    for i in range(n) for j in range(i + 1, n))):
            return offsets
        distance *= ORBIT_GROWTH


def place_group(l1_name, agents, agent_to_tools, parts_of, agent_distance,
                tool_distance, padding, agent_turn="top", tool_turn="top"):
    """Place one L1 group around (0, 0).

    parts_of(kind, name) gives a circle's parts around (0, 0). A tool that two of
    the group's agents share is placed once, with the last of them, as on the
    overview. Returns {"L1": {name: (x, y)}, "Agent": ..., "Tool": ...} and the
    bounds of the whole group.
    """
    home = {tool: agent for agent in agents for tool in agent_to_tools.get(agent, [])}
    clusters = []
    tool_offsets = {}
    for agent in agents:
        tools = [t for t in agent_to_tools.get(agent, []) if home[t] == agent]
        cluster = parts_of("Agent", agent)
        tool_parts = [parts_of("Tool", tool) for tool in tools]
        if tools:
            offsets = orbit(cluster, tool_parts, tool_distance, padding, tool_turn)
            for tool, parts, offset in zip(tools, tool_parts, offsets):
                tool_offsets[tool] = offset
                cluster = cluster + [p.moved(*offset) for p in parts]
        clusters.append(cluster)

    everything = parts_of("L1", l1_name)
    agent_offsets = orbit(everything, clusters, agent_distance, padding, agent_turn)
    centers = {"L1": {l1_name: (0, 0)}, "Agent": {}, "Tool": {}}
    for agent, cluster, (x, y) in zip(agents, clusters, agent_offsets):
        centers["Agent"][agent] = (x, y)
        everything = everything + [p.moved(x, y) for p in cluster]
    for tool, (dx, dy) in tool_offsets.items():
        x, y = centers["Agent"][home[tool]]
        centers["Tool"][tool] = (x + dx, y + dy)
    return centers, bounds(everything)


def fit(centers, group_bounds, area, max_scale):
    """Scale a placed group up or down to fill area (left, top, right, bottom),
    centred in it. Returns the new centers, as whole EMU, and the scale used."""
    left, top, right, bottom = group_bounds
    scale = min((area[2] - area[0]) / (right - left),
                (area[3] - area[1]) / (bottom - top), max_scale)
    dx = (area[0] + area[2]) / 2 - scale * (left + right) / 2
    dy = (area[1] + area[3]) / 2 - scale * (top + bottom) / 2
    return {kind: {name: (round(x * scale + dx), round(y * scale + dy))
                   for name, (x, y) in named.items()}
            for kind, named in centers.items()}, scale


def _line_hits_box(a, b, box):
    """Whether the straight line from a to b passes through a box."""
    enter, leave = 0.0, 1.0
    for start, end, low, high in ((a[0], b[0], box.left, box.right),
                                  (a[1], b[1], box.top, box.bottom)):
        delta = end - start
        if delta == 0:
            if not low <= start <= high:
                return False
            continue
        t1, t2 = sorted(((low - start) / delta, (high - start) / delta))
        enter, leave = max(enter, t1), min(leave, t2)
    return enter < leave


def _line_hits_disc(a, b, disc):
    """Whether the straight line from a to b passes behind a circle."""
    dx, dy = b[0] - a[0], b[1] - a[1]
    t = ((disc.x - a[0]) * dx + (disc.y - a[1]) * dy) / (dx * dx + dy * dy)
    t = min(1, max(0, t))
    return math.hypot(a[0] + t * dx - disc.x, a[1] + t * dy - disc.y) < disc.r


def count_crossings(centers, pairs, parts_of):
    """(circles, labels) that lines run behind or through. A line behind a third
    circle reads as two lines, so callers treat the first number as worse.
    pairs lists ((kind, name), (kind, name)) for each line that will be drawn."""
    placed = {(kind, name): [p.moved(*center) for p in parts_of(kind, name)]
              for kind, named in centers.items() for name, center in named.items()}
    circles = labels = 0
    for begin, end in pairs:
        a, b = centers[begin[0]][begin[1]], centers[end[0]][end[1]]
        for owner, parts in placed.items():
            if owner not in (begin, end):
                circles += _line_hits_disc(a, b, parts[0])
            labels += sum(_line_hits_box(a, b, p) for p in parts if isinstance(p, Box))
    return circles, labels


# An arrangement with fewer crossings may be this much smaller than the largest.
WORTH_SHRINKING_TO = 0.8


def best_group(l1_name, agents, agent_to_tools, parts_of, agent_distance,
               tool_distance, padding, area, max_scale, pairs=()):
    """Place a group each way round and return fit()'s result for the clearest one:
    of those nearly as large as the largest, the one with the fewest crossings,
    then the largest. The overview's arrangement wins a tie."""
    options = []
    for agent_turn in TURNS:
        for tool_turn in TURNS:
            centers, group_bounds = place_group(
                l1_name, agents, agent_to_tools, parts_of, agent_distance,
                tool_distance, padding, agent_turn, tool_turn)
            crossings = count_crossings(centers, pairs, parts_of)
            options.append((crossings, *fit(centers, group_bounds, area, max_scale)))
    largest = max(scale for _, _, scale in options)
    big_enough = [o for o in options if o[2] >= WORTH_SHRINKING_TO * largest]
    _, centers, scale = min(big_enough, key=lambda o: (o[0], -o[2]))
    return centers, scale
