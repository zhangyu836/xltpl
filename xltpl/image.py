from copy import deepcopy
from openpyxl.drawing.image import Image

# to avoid file closed error
class Cache():

    def __init__(self):
        self.map = {}

    def get_data(self, key):
        return self.map.get(key)

    def set_data(self, key, data):
        self.map[key] = data

    def clear(self):
        self.map.clear()


img_cache = Cache()
data_cache = Cache()

class Img(Image):

    def __init__(self, image):
        self.copy_ref(image)

    def copy_ref(self, image):
        self.anchor = deepcopy(image.anchor)
        self.ref = image.ref
        self.width = image.width
        self.height = image.height
        self.format = image.format

    def set_ref(self, ref):
        # Store current anchor before reinitializing
        old_anchor = self.anchor
        old_width = self.width
        old_height = self.height
        old_format = self.format
        super(Img, self).__init__(ref)
        # Restore custom anchor if it was set
        if old_anchor and old_anchor != self.anchor:
            self.anchor = old_anchor
        # Restore width/height if they were customized
        if old_width != self.width:
            self.width = old_width
        if old_height != self.height:
            self.height = old_height

    @property
    def path(self):
        key = self.key
        path = img_cache.get_data(key)
        if path:
            return path
        path = super(Img, self).path
        img_cache.set_data(key, path)
        return path

    def _data(self):
        key = self.key
        data = data_cache.get_data(key)
        if data:
            return data
        data = super(Img, self)._data()
        data_cache.set_data(key, data)
        return data

    @property
    def key(self):
        return id(self.ref)




