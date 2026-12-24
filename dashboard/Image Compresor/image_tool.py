import os
import re
import threading
import tkinter as tk
from queue import Queue
from PIL import Image, ImageOps

IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".ico", ".tiff")

SCALE_RE = re.compile(r"^\s*([+]?\d*\.?\d+)\s*[xX\u00d7]\s*$")
SIZE_RE = re.compile(r"^\s*(\d+)\s*[xX\u00d7]\s*(\d+)\s*$")

FORMAT_EXT = {"PNG": "png", "WEBP": "webp", "JPG": "jpg", "BMP": "bmp"}


def parse_geometry(text):
    """Return ("scale", f) or ("size", w, h). Raise ValueError if invalid."""
    m = SCALE_RE.match(text)
    if m:
        f = float(m.group(1))
        if f <= 0:
            raise ValueError("Invalid geometry: %r" % text)
        if f > 1.0:
            f = 1.0
        return ("scale", f)
    m = SIZE_RE.match(text)
    if m:
        w, h = int(m.group(1)), int(m.group(2))
        if w < 1 or h < 1:
            raise ValueError("Invalid geometry: %r" % text)
        return ("size", w, h)
    raise ValueError("Invalid geometry: %r" % text)


class ImageToolApp:
    def __init__(self, root):
        self.root = root
        root.title("Image Tool")

        self.images = []  # list of (path, display_name)

        self.op = tk.StringVar(value="Convert")
        self.format_var = tk.StringVar(value="PNG")
        self.quality_var = tk.IntVar(value=75)
        self.maxdim_var = tk.IntVar(value=0)
        self.geometry_var = tk.StringVar(value="1x")

        self.queue = Queue()
        self.worker = threading.Thread(target=self.worker_loop, daemon=True)
        self.worker.start()

        self.build_ui()
        self.root.after(100, self.poll)

    # ---------------- UI ----------------
    def build_ui(self):
        tk.Label(self.root, text="Image Tool").pack(pady=6)

        tk.Button(self.root, text="Select Images", command=self.select_images).pack(side=tk.LEFT, padx=5)
        tk.Button(self.root, text="Select Folder", command=self.select_folder).pack(side=tk.LEFT, padx=5)
        tk.Button(self.root, text="Run", command=self.run).pack(side=tk.LEFT, padx=5)

        frame = tk.Frame(self.root)
        frame.pack(pady=6)

        for op in ("Convert", "Compress", "Resize"):
            tk.Radiobutton(frame, text=op, variable=self.op, value=op).pack(side=tk.LEFT, padx=5)

        # Convert options
        self.format_box = tk.Frame(frame)
        self.format_box.pack(side=tk.LEFT, padx=5)
        for ext in ("PNG", "WEBP", "JPG", "BMP"):
            tk.Radiobutton(self.format_box, text=ext, variable=self.format_var, value=ext).pack(side=tk.LEFT, padx=2)

        # Compress options
        self.compress_box = tk.Frame(frame)
        self.compress_box.pack(side=tk.LEFT, padx=5)
        tk.Label(self.compress_box, text="Quality:").pack(side=tk.LEFT)
        tk.Spinbox(self.compress_box, from_=0, to=100, textvariable=self.quality_var, width=4).pack(side=tk.LEFT)
        tk.Label(self.compress_box, text="Max dim:").pack(side=tk.LEFT, padx=5)
        tk.Spinbox(self.compress_box, from_=0, to=5000, textvariable=self.maxdim_var, width=4).pack(side=tk.LEFT)

        # Resize option
        self.resize_box = tk.Frame(frame)
        self.resize_box.pack(side=tk.LEFT, padx=5)
        tk.Label(self.resize_box, text="Geometry:").pack(side=tk.LEFT)
        tk.Entry(self.resize_box, textvariable=self.geometry_var, width=10).pack(side=tk.LEFT, padx=2)

        self.status_var = tk.Label(self.root, text="Idle")
        self.status_var.pack(pady=4)

        self.log_text = tk.Text(self.root, height=12, width=60)
        self.log_text.pack(padx=10, pady=4)
        self.log_text.configure(state="disabled")

    def log(self, msg):
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.configure(state="disabled")
        self.log_text.see(tk.END)

    # ---------------- selection ----------------
    def select_images(self):
        paths = tk.filedialog.askopenfilenames(title="Select images")
        self.images = [(p, os.path.basename(p)) for p in paths
                       if p.lower().endswith(IMAGE_EXTS)]

    def select_folder(self):
        folder = tk.filedialog.askdirectory()
        if not folder:
            return
        self.images = []
        for n in sorted(os.listdir(folder)):
            p = os.path.join(folder, n)
            if os.path.isfile(p) and n.lower().endswith(IMAGE_EXTS):
                self.images.append((p, n))

    # ---------------- run / polling ----------------
    def run(self):
        self.queue.put(("run", self.op.get(), self.format_var.get(),
                        int(self.quality_var.get()), int(self.maxdim_var.get()),
                        self.geometry_var.get()))
        self.status_var.set("Processing...")

    def poll(self):
        # Poll the queue and handle exactly one result per poll cycle.
        try:
            task = self.queue.get_nowait()
        except Exception:
            self.root.after(100, self.poll)
            return
        if task[0] == "result":
            _, name, ok, extra = task
            if ok:
                self.log("%s: OK (output=%s)" % (name, extra))
            else:
                self.log("%s: %s" % (name, extra))
            self.status_var.set("Done")
        # "run"/"image" tasks are consumed by the worker thread
        self.root.after(100, self.poll)

    # ---------------- worker ----------------
    def worker_loop(self):
        while True:
            task = self.queue.get()
            if task[0] == "run":
                _, op, fmt, quality, maxdim, geometry = task
                for path, _name in list(self.images):
                    self.queue.put(("image", path, _name, op, fmt, quality, maxdim, geometry))
            elif task[0] == "image":
                path, name = task[1], task[2]
                op, fmt, quality, maxdim, geometry = task[3], task[4], task[5], task[6], task[7]
                try:
                    ok, extra = self.process_one(op, fmt, quality, maxdim, geometry, path)
                    self.queue.put(("result", name, ok, extra))
                except Exception as e:
                    self.queue.put(("result", name, False, "ERROR: %s" % e))

    # ---------------- image processing ----------------
    def open_image(self, path):
        img = Image.open(path)
        img.load()
        img = ImageOps.exif_transpose(img)
        if img.mode in ("RGBA", "LA", "PA") or (img.mode == "P" and "transparency" in img.info):
            img = img.convert("RGBA")
            has_alpha = True
        else:
            img = img.convert("RGB")
            has_alpha = False
        return img, has_alpha

    def process_one(self, op, fmt, quality, maxdim, geometry, path):
        if op == "Convert":
            img, _has_alpha = self.open_image(path)
            if fmt == "JPG":
                img = img.convert("RGB")
            elif fmt in ("PNG", "WEBP"):
                if img.mode != "RGBA":
                    img = img.convert("RGBA")
            elif fmt == "BMP":
                if img.mode != "RGB":
                    img = img.convert("RGB")
            out = os.path.splitext(path)[0] + "." + FORMAT_EXT[fmt]
            img.save(out)
            return True, out

        if op == "Compress":
            img, has_alpha = self.open_image(path)
            if maxdim > 0:
                w, h = img.size
                s = min(maxdim / max(w, h), 1.0)
                img = img.resize((max(1, round(w * s)), max(1, round(h * s))))
            if not has_alpha:
                img = img.convert("RGB")
            out = os.path.splitext(path)[0] + ".webp"
            img.save(out, quality=int(quality), method=6)
            return True, out

        if op == "Resize":
            mode, arg = parse_geometry(geometry)
            img, has_alpha = self.open_image(path)
            if mode == "scale":
                f = arg
                w, h = img.size
                nw = max(1, round(w * f))
                nh = max(1, round(h * f))
            else:
                tw, th = arg
                w, h = img.size
                s = min(tw / w, th / h, 1.0)
                nw = max(1, round(w * s))
                nh = max(1, round(h * s))
            img = img.resize((nw, nh))
            if not has_alpha:
                img = img.convert("RGB")
            out = os.path.splitext(path)[0] + ".webp"
            img.save(out)
            return True, out

        raise ValueError("Unknown operation: %s" % op)


def main():
    root = tk.Tk()
    app = ImageToolApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
