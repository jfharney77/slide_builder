"""The orbit and cluster maths that keeps circles from overlapping."""

import math

import pytest
from pptx.util import Inches

import main


@pytest.mark.parametrize("radius,padding", [(10.0, 0.0), (7.5, 2.0)])
def test_one_child_only_needs_to_clear_its_own_radius(radius, padding):
    assert main._min_orbit_radius(1, radius, padding) == radius + padding


def test_two_children_sit_on_opposite_sides():
    # 2 * orbit = 2 * radius + padding
    assert main._min_orbit_radius(2, 10.0, 4.0) == pytest.approx(12.0)


def test_six_children_need_an_orbit_of_one_diameter_plus_padding():
    # sin(pi/6) = 0.5, so orbit = 2 * (radius + padding / 2)
    assert main._min_orbit_radius(6, 10.0, 4.0) == pytest.approx(24.0)


@pytest.mark.parametrize("n", range(2, 25))
def test_adjacent_children_just_clear_each_other(n):
    radius, padding = 10.0, 3.0
    orbit = main._min_orbit_radius(n, radius, padding)
    chord = 2 * orbit * math.sin(math.pi / n)
    assert chord == pytest.approx(2 * radius + padding)


def test_safe_distance_keeps_a_larger_configured_distance():
    assert main._safe_orbit_distance(3, 10.0, 1000.0, 0.0) == 1000.0


def test_safe_distance_grows_a_configured_distance_that_is_too_small():
    minimum = main._min_orbit_radius(8, 10.0, 2.0)
    assert main._safe_orbit_distance(8, 10.0, 1.0, 2.0) == minimum


def _min_gap(points, radius):
    """Smallest gap between the edges of any two circles of this radius."""
    gaps = [math.dist(a, b) - 2 * radius
            for i, a in enumerate(points) for b in points[i + 1:]]
    return min(gaps)


@pytest.mark.parametrize("n", [2, 3, 5, 8, 13])
def test_surrounding_children_never_overlap(n):
    radius, padding = Inches(0.15), Inches(0.05)
    children = [f"c{i}" for i in range(n)]
    centers = main._calc_surrounding_positions(
        {"p": children}, {"p": (Inches(5), Inches(3))}, Inches(0.1),
        child_radius=radius, padding=padding)
    assert set(centers) == set(children)
    # Positions are rounded to whole EMU; allow a couple of EMU for that.
    assert _min_gap(list(centers.values()), radius) >= padding - 2


def test_first_child_is_straight_above_its_parent():
    centers = main._calc_surrounding_positions(
        {"p": ["a", "b", "c"]}, {"p": (1000, 1000)}, 500)
    assert centers["a"] == (1000, 500)


def test_children_of_a_parent_with_no_position_are_skipped():
    centers = main._calc_surrounding_positions(
        {"p": ["a"], "missing": ["b"]}, {"p": (0, 0)}, 100)
    assert set(centers) == {"a"}


CLUSTERS = {
    "Big": [f"a{i}" for i in range(12)],
    "Small": ["b0"],
    "Mid": ["c0", "c1", "c2", "c3", "c4"],
    "Pair": ["d0", "d1"],
}


def _layout(distance_inches=1.0):
    agent_size = Inches(0.4)
    padding = Inches(0.05)
    l1_centers, agent_centers = main._calc_l1_agents_surrounding(
        CLUSTERS, {"center_distance_inches": distance_inches}, agent_size,
        padding=padding, top_margin=Inches(0.5))
    return l1_centers, agent_centers, agent_size // 2, padding


@pytest.mark.parametrize("distance_inches", [0.1, 1.0])
def test_agents_in_a_cluster_never_overlap(distance_inches):
    _, agent_centers, radius, padding = _layout(distance_inches)
    for agents in CLUSTERS.values():
        if len(agents) > 1:
            points = [agent_centers[a] for a in agents]
            assert _min_gap(points, radius) >= padding - 2


@pytest.mark.parametrize("distance_inches", [0.1, 1.0])
def test_neighbouring_clusters_never_overlap(distance_inches):
    l1_centers, agent_centers, radius, _ = _layout(distance_inches)
    names = list(CLUSTERS)

    def reach(name):
        cx, cy = l1_centers[name]
        return max(math.dist((cx, cy), agent_centers[a]) for a in CLUSTERS[name]) + radius

    for left, right in zip(names, names[1:]):
        assert l1_centers[left][1] == l1_centers[right][1]  # one row
        gap = l1_centers[right][0] - l1_centers[left][0]
        assert gap >= reach(left) + reach(right)
