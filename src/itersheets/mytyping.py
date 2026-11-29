#from collections.abc import Callable, Collection, Sequence, Generator
from collections.abc import Sequence, Collection, Iterator, Callable
#Examples:
#   Generator[SampleImageBase,None,None]
from typing import Self, Any #Hashable, TextIO, BinaryIO
from .style import iterStyle

type type_fields = Sequence[str]
type type_style = iterStyle
