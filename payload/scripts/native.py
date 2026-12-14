"""Small late-bound PowerPoint helpers. All page and shape IDs are one-based."""
import shutil
import tempfile
from contextlib import contextmanager
from pathlib import Path
from uuid import uuid4


@contextmanager
def saved_copy(app, path):
    """Open a unique read-only copy; never close or alter a user's open presentation."""
    path = Path(path)
    with tempfile.TemporaryDirectory(prefix='pptx-review-') as folder:
        snapshot = Path(folder)/(uuid4().hex + path.suffix)
        shutil.copyfile(path, snapshot)
        deck = app.Presentations.Open(str(snapshot), -1, 0, 0)
        try:
            yield deck, snapshot
        finally:
            deck.Close()

def page_from(deck, source, page):
    index = deck.Slides.Count
    count = deck.Slides.InsertFromFile(str(Path(source).resolve()), index, page, page)
    if count != 1:
        raise ValueError(f'Expected one slide from {source}, page {page}; got {count}')
    return deck.Slides.Item(index + 1)

def next_state(slide):
    return slide.Duplicate().Item(1)

def by_id(slide, shape_id):
    def walk(shapes):
        for i in range(1, shapes.Count + 1):
            sh = shapes.Item(i)
            yield sh
            if sh.Type == 6:
                yield from walk(sh.GroupItems)
    return next(sh for sh in walk(slide.Shapes) if sh.Id == shape_id)

def put_notes(slide, spoken):
    shapes = slide.NotesPage.Shapes
    for i in range(1, shapes.Count + 1):
        sh = shapes.Item(i)
        if sh.Type == 14 and sh.PlaceholderFormat.Type == 2:
            sh.TextFrame.TextRange.Text = spoken.replace('\r\n','\n').replace('\n','\r')
            return
    raise ValueError(f'Slide {slide.SlideIndex} has no notes body placeholder')
