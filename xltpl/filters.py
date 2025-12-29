from jinja2 import pass_environment

def add_filter(filter):
    def wrapper(env, *args):
        cell_node = env.node_map.current_node.current_cell
        cell_node.add_filter(filter, args)
        return ''
    return wrapper


class ImageMarker:
    """Marker object to represent an image in template rendering.
    
    This allows {{ }} syntax to work with images by returning a special
    object that gets processed in the finalize hook.
    """
    def __init__(self, path, width=None, height=None):
        self.path = path
        self.width = width
        self.height = height
        self._is_image_marker = True
    
    def __str__(self):
        # Return empty string so cell appears empty in Excel
        return ''
    
    def __repr__(self):
        return f'ImageMarker({self.path}, {self.width}x{self.height})'


@pass_environment
def img_filter(env, image_path, width=None, height=None):
    """Image filter for embedding images in Excel cells.
    
    Supports both {{ }} and {% xv %} syntax:
        {{ image_path | img(150, 120) }}        # Recommended - standard Jinja2
        {% xv image_path | img(150, 120) %}     # Legacy - still works
    
    Returns ImageMarker for {{ }} syntax, or stores in env for {% xv %} syntax.
    """
    import os
    import six
    
    if not image_path:
        return ''
    
    # Check if file exists
    try:
        from PIL.ImageFile import ImageFile
        if isinstance(image_path, ImageFile):
            path = image_path
        else:
            fname = six.text_type(image_path)
            if not os.path.exists(fname):
                return ''
            path = fname
    except ImportError:
        return ''
    
    # Return ImageMarker for {{ }} syntax
    # The finalize hook will process this
    return ImageMarker(path, width, height)
