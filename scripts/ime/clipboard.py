"""Offer synthetic MIME types on the disposable GTK test desktop."""
import base64
import ctypes as C
import json
import os
import sys

if os.getenv("DISPLAY") != ":99" or not os.path.exists("/.dockerenv"):
    raise SystemExit("This fixture requires the isolated test desktop")

gtk = C.CDLL("libgtk-3.so.0")
gdk = C.CDLL("libgdk-3.so.0")
ptr = C.c_void_p


class Target(C.Structure):
    _fields_ = [("target", C.c_char_p), ("flags", C.c_uint), ("info", C.c_uint)]


def func(lib, name, ret, *args):
    f = getattr(lib, name)
    f.restype = ret
    f.argtypes = args
    return f


gtk.gtk_init(None, None)
atom = func(gdk, "gdk_atom_intern", ptr, C.c_char_p, C.c_int)
clip = func(gtk, "gtk_clipboard_get", ptr, ptr)(atom(b"CLIPBOARD", 0))
items = [(key.encode(), base64.b64decode(value, validate=True)) for key, value in json.load(sys.stdin).items()]
targets = (Target * len(items))(*(Target(key, 0, i) for i, (key, _) in enumerate(items)))
write = func(gtk, "gtk_selection_data_set", None, ptr, ptr, C.c_int, C.c_char_p, C.c_int)
offer = func(gtk, "gtk_clipboard_set_with_data", C.c_int, ptr, ptr, C.c_uint, ptr, ptr, ptr)


@C.CFUNCTYPE(None, ptr, ptr, C.c_uint, ptr)
def callback(owner, data, index, user):
    key, value = items[index]
    write(data, atom(key, 0), 8, value, len(value))


@C.CFUNCTYPE(None, ptr, ptr)
def clear(owner, user):
    gtk.gtk_main_quit()


if not offer(clip, targets, len(items), callback, clear, None):
    raise RuntimeError("clipboard unavailable")
print("ready", flush=True)
gtk.gtk_main()
