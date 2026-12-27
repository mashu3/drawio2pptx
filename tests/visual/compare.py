"""Finds the visible differences between two pictures of a diagram, one of draw.io and one of PowerPoint."""
from dataclasses import dataclass
from typing import List, Tuple

import numpy as np
from PIL import Image
from scipy import ndimage

REACH = 3  # px that something may be off
CONTRAST = 40  # difference of a color channel that counts
BLUR = 1.2  # px. It makes thin lines equal that are between two pixels in one picture
SMALLEST = 12  # px of a spot that counts


@dataclass
class Spot:
    """A place that looks different."""
    x: int
    y: int
    w: int
    h: int
    missing: int  # px that only draw.io has
    extra: int  # px that only PowerPoint has

    @property
    def size(self) -> int:
        return self.missing + self.extra


def read_picture(path) -> np.ndarray:
    """Read a picture that is twice as large as the diagram, in the size of the diagram."""
    image = Image.open(path).convert("RGB")
    return np.asarray(image.reduce(2), dtype=np.float32)


def _ink(picture: np.ndarray) -> np.ndarray:
    """What differs from the background, which is the most common color at the edges."""
    edges = np.concatenate([picture[0], picture[-1], picture[:, 0], picture[:, -1]])
    colors, counts = np.unique(edges, axis=0, return_counts=True)
    return np.abs(picture - colors[counts.argmax()]).max(axis=2)


def find_offsets(first: np.ndarray, second: np.ndarray, count: int = 4) -> List[Tuple[int, int]]:
    """Where the second picture could be placed on the first one, so that they fit."""
    a, b = _ink(first), _ink(second)
    height, width = a.shape[0] + b.shape[0], a.shape[1] + b.shape[1]
    match = np.fft.irfft2(np.fft.rfft2(a, (height, width)) * np.conj(np.fft.rfft2(b, (height, width))), (height, width))
    offsets = []
    for _ in range(count):
        y, x = (int(value) for value in np.unravel_index(int(match.argmax()), match.shape))
        offsets.append((x if x < a.shape[1] else x - width, y if y < a.shape[0] else y - height))
        match[max(y - 9, 0):y + 10, max(x - 9, 0):x + 10] = -np.inf
    return offsets


def place(picture: np.ndarray, x: int, y: int, like: np.ndarray) -> np.ndarray:
    """Move a picture to another place. What is around it gets the background of the other picture."""
    shape = like.shape
    result = np.empty(shape, dtype=np.float32)
    result[:] = like[0, 0]
    top, left = max(y, 0), max(x, 0)
    part = picture[max(-y, 0):, max(-x, 0):][:max(shape[0] - top, 0), :max(shape[1] - left, 0)]
    result[top:top + part.shape[0], left:left + part.shape[1]] = part
    return result


def _not_found(picture: np.ndarray, other: np.ndarray) -> np.ndarray:
    """Pixels whose color is not near the same place of the other picture."""
    size = (2 * REACH + 1, 2 * REACH + 1, 1)
    low, high = ndimage.minimum_filter(other, size), ndimage.maximum_filter(other, size)
    return (np.maximum(low - picture, picture - high) > CONTRAST).any(axis=2)


def find_spots(first: np.ndarray, second: np.ndarray) -> List[Spot]:
    """Compare two pictures of the same size. The largest differences come first."""
    first, second = (ndimage.gaussian_filter(picture, (BLUR, BLUR, 0)) for picture in (first, second))
    missing, extra = _not_found(first, second), _not_found(second, first)
    labels, _ = ndimage.label(ndimage.binary_dilation(missing | extra, iterations=5))
    spots = []
    for number, (rows, columns) in enumerate(ndimage.find_objects(labels), 1):
        inside = labels[rows, columns] == number
        spot = Spot(
            columns.start, rows.start, columns.stop - columns.start, rows.stop - rows.start,
            int((missing[rows, columns] & inside).sum()), int((extra[rows, columns] & inside).sum()),
        )
        if spot.size >= SMALLEST:
            spots.append(spot)
    return sorted(spots, key=lambda spot: -spot.size)
