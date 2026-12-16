"""Work limits independent of ZIP size."""

from dataclasses import dataclass, field
from typing import Iterable

from deckink.errors import DeckinkError
from deckink.models import Finding

MAX_SHAPES = 50_000
MAX_COMPARISONS = 2_000_000
MAX_FINDINGS = 10_000
EPSILON_PT = 1e-6


@dataclass
class Budget:
    shapes: int = 0
    comparisons: dict[int, int] = field(default_factory=dict)

    def count_shapes(self, n: int = 1) -> None:
        self.shapes += n
        if self.shapes > MAX_SHAPES:
            raise DeckinkError(f"Shape limit exceeded ({MAX_SHAPES})")

    def pairs(self, slide: int, boxes, *, vertical: bool = False):
        """Sweep intervals and charge only active candidates to this slide."""
        intervals = sorted((b.top, b.bottom, i) if vertical else (b.left, b.right, i)
                           for i, b in enumerate(boxes))
        active = {}
        count = self.comparisons.get(slide, 0)
        for start, end, i in intervals:
            expired = []
            for j, previous_end in active.items():
                if previous_end <= start:
                    expired.append(j)
                    continue
                count += 1
                if count > MAX_COMPARISONS:
                    raise DeckinkError(f"Overlap comparison limit exceeded on slide {slide} ({MAX_COMPARISONS})")
                yield (i, j) if i < j else (j, i)
            for j in expired:
                del active[j]
            active[i] = end
        self.comparisons[slide] = count


class Findings(list[Finding]):
    """Bound intermediate rule results as well as the combined report."""

    def append(self, item: Finding) -> None:
        if len(self) >= MAX_FINDINGS:
            raise DeckinkError(f"Finding limit exceeded ({MAX_FINDINGS})")
        super().append(item)

    def extend(self, items: Iterable[Finding]) -> None:
        for item in items:
            self.append(item)
