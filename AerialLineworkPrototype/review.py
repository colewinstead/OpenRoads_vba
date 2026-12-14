"""Offline desktop review. Only explicitly accepted lines are passed back to ORD."""
import json
import os
from pathlib import Path
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from threading import Event

COLORS = {'PAVEMENT': '#51e2ff', 'CURB': '#ffbd45', 'SIDEWALK': '#9bf58b'}


def trace(job, cancelled=None):
    config = Path(os.environ['LOCALAPPDATA']) / 'USGSTerrainDownloaderConfig'
    settings = json.loads((config / 'runtime-environment.json').read_text(encoding='utf-8-sig'))
    python = (config / 'runtime-python.txt').read_text(encoding='utf-8-sig').strip()
    env = os.environ.copy()
    for key in ('PYTHONHOME', 'PYTHONPATH', 'GDAL_DATA', 'PROJ_DATA'):
        if key in settings:
            env[key] = settings[key]
    env['PATH'] = settings.get('PATH_prepend', '') + os.pathsep + env['PATH']
    env['PROJ_NETWORK'] = 'OFF'
    with subprocess.Popen([python, str(Path(__file__).with_name('trace.py')), str(job)], env=env, cwd=job,
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8', errors='replace',
                          creationflags=subprocess.CREATE_NO_WINDOW) as process:
        while True:
            if cancelled is not None and cancelled.is_set():
                process.terminate()
                process.communicate()
                return False
            try:
                stdout, stderr = process.communicate(timeout=0.25 if cancelled is not None else None)
                break
            except subprocess.TimeoutExpired:
                continue
        if process.returncode:
            raise RuntimeError((stderr or stdout or 'The trace worker exited early.').strip())
    return True


def write_approved(path, candidates, approved):
    pending = path.with_suffix('.tmp')
    with pending.open('w', encoding='ascii', newline='') as output:
        for index in sorted(approved):
            line = candidates[index]
            coordinates = '\t'.join(format(value, '.17g') for pair in line['xy'] for value in pair)
            output.write(f"{line['kind']}\t{coordinates}\r\n")
    pending.replace(path)


def trace_with_progress(job):
    import tkinter as tk
    from tkinter import ttk

    root = tk.Tk()
    root.title('Aerial Linework Prototype')
    root.resizable(False, False)
    cancelled = Event()
    root.protocol('WM_DELETE_WINDOW', cancelled.set)
    ttk.Label(root, text='Tracing your AOI from the attached aerial…', padding=(20, 16, 20, 8)).pack()
    bar = ttk.Progressbar(root, mode='indeterminate', length=300)
    bar.pack(padx=20, pady=(0, 18))
    ttk.Button(root, text='Cancel', command=cancelled.set).pack(pady=(0, 14))
    bar.start(13)
    with ThreadPoolExecutor(max_workers=1) as pool:
        task = pool.submit(trace, job, cancelled)

        def poll():
            if task.done():
                root.destroy()
            else:
                root.after(150, poll)

        root.after(150, poll)
        root.mainloop()
        return task.result() and not cancelled.is_set()


class Review:
    def __init__(self, job):
        import tkinter as tk
        from tkinter import ttk
        from PIL import Image, ImageTk

        self.image_tk = ImageTk
        self.image_mode = Image.Resampling.BILINEAR
        data = json.loads((job / 'preview.json').read_text(encoding='utf-8'))
        self.candidates = data['candidates']
        self.outline = data['outline']
        self.job = job
        self.approved = set()
        self.rejected = set()
        self.image = Image.open(job / 'preview.png')
        self.scale = min(850 / self.image.width, 620 / self.image.height, 2)
        self.root = tk.Tk()
        self.root.title('Aerial Linework Prototype | Review')
        self.root.geometry('1160x740')
        self.root.minsize(780, 480)
        self.root.bind('<Escape>', lambda event: self.root.destroy())
        self.status = tk.StringVar()
        message = 'Select a line in the image or list. Accept, reject, or change its feature type.'
        ttk.Label(self.root, text=message, padding=10).pack(anchor='w')
        source = f"{data['image_name']}  |  AOI coverage {data['usable_coverage']:.1%}  |  " if 'image_name' in data else ''
        ttk.Label(self.root, text=f"{source}Pixel size {data['pixel_m']:.2f} m  |  Wheel to zoom, right-drag to pan",
                  padding=(10, 0, 10, 8)).pack(anchor='w')
        body = ttk.Frame(self.root, padding=(10, 0, 10, 0))
        body.pack(fill='both', expand=True)
        self.canvas = tk.Canvas(body, background='#17232d', highlightthickness=0)
        self.canvas.pack(side='left', fill='both', expand=True)
        sidebar = ttk.Frame(body, padding=(10, 0, 0, 0))
        sidebar.pack(side='right', fill='y')
        wrapper = ttk.Frame(sidebar)
        wrapper.pack(fill='both', expand=True)
        self.list = tk.Listbox(wrapper, width=30, exportselection=False)
        scroll = ttk.Scrollbar(wrapper, command=self.list.yview)
        self.list.configure(yscrollcommand=scroll.set)
        self.list.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        for i in range(len(self.candidates)):
            self.list.insert('end', self.describe(i))
        self.list.bind('<<ListboxSelect>>', lambda event: self.refresh())
        self.canvas.bind('<Button-1>', self.select_on_image)
        self.canvas.bind('<MouseWheel>', self.zoom)
        self.canvas.bind('<ButtonPress-3>', lambda event: self.canvas.scan_mark(event.x, event.y))
        self.canvas.bind('<B3-Motion>', lambda event: self.canvas.scan_dragto(event.x, event.y, gain=1))
        self.type = ttk.Combobox(sidebar, values=list(COLORS), state='readonly')
        self.type.pack(fill='x', pady=(6, 2))
        self.type.bind('<<ComboboxSelected>>', self.reclassify)
        ttk.Button(sidebar, text='Accept selected', command=lambda: self.mark(True)).pack(fill='x', pady=2)
        ttk.Button(sidebar, text='Reject selected', command=lambda: self.mark(False)).pack(fill='x', pady=2)
        footer = ttk.Frame(self.root, padding=10)
        footer.pack(fill='x')
        ttk.Label(footer, textvariable=self.status).pack(side='left')
        self.apply = ttk.Button(footer, text='Return approved lines to OpenRoads', command=self.finish)
        self.apply.pack(side='right')
        ttk.Button(footer, text='Cancel', command=self.root.destroy).pack(side='right', padx=8)
        self.paint()

    def selected(self):
        selection = self.list.curselection()
        return selection[0] if selection else None

    def describe(self, i):
        state = 'Accepted' if i in self.approved else 'Rejected' if i in self.rejected else 'Pending'
        return f"{i + 1:04d}   {self.candidates[i]['kind'].title():10s} {state}"

    def update_row(self, i):
        self.list.delete(i)
        self.list.insert(i, self.describe(i))
        self.list.selection_set(i)
        self.refresh()

    def mark(self, accepted):
        i = self.selected()
        if i is not None:
            if accepted:
                if i not in self.approved and len(self.approved) >= 1500:
                    self.status.set('This DGN write can include up to 1,500 approved lines.')
                    return
                self.approved.add(i)
                self.rejected.discard(i)
            else:
                self.approved.discard(i)
                self.rejected.add(i)
            self.update_row(i)

    def reclassify(self, event):
        i = self.selected()
        if i is not None:
            self.candidates[i]['kind'] = self.type.get()
            self.approved.discard(i)
            self.rejected.discard(i)
            self.update_row(i)

    def coords(self, points):
        return [value * self.scale for point in points for value in point]

    def paint(self):
        size = tuple(max(1, round(axis * self.scale)) for axis in self.image.size)
        self.photo = self.image_tk.PhotoImage(self.image.resize(size, self.image_mode))
        self.canvas.delete('all')
        self.canvas.configure(scrollregion=(0, 0, *size))
        self.canvas.create_image(0, 0, anchor='nw', image=self.photo)
        self.canvas.create_line(*self.coords(self.outline), fill='white', dash=(6, 5))
        self.lines = [self.canvas.create_line(*self.coords(each['pixels']), tags=('candidate', str(i)))
                      for i, each in enumerate(self.candidates)]
        self.refresh()

    def refresh(self):
        selected = self.selected()
        self.type.set(self.candidates[selected]['kind'] if selected is not None else '')
        for i, (item, candidate) in enumerate(zip(self.lines, self.candidates)):
            self.canvas.itemconfigure(item, fill='white' if i == selected else COLORS[candidate['kind']],
                                      width=4 if i == selected else 3 if i in self.approved else 2,
                                      state='hidden' if i in self.rejected and i != selected else 'normal')
        if selected is not None:
            self.canvas.tag_raise(self.lines[selected])
        self.apply.configure(state='normal' if self.approved else 'disabled')
        self.status.set(f'{len(self.candidates)} candidates  |  {len(self.approved)} approved' if self.candidates
                        else 'No candidates found in this AOI. Try clearer or higher-resolution imagery.')

    def select_on_image(self, event):
        x, y = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        for item in reversed(self.canvas.find_overlapping(x - 4, y - 4, x + 4, y + 4)):
            tags = self.canvas.gettags(item)
            if 'candidate' in tags:
                i = int(tags[1])
                self.list.selection_clear(0, 'end')
                self.list.selection_set(i)
                self.list.see(i)
                self.refresh()
                break

    def zoom(self, event):
        old_scale = self.scale
        x = self.canvas.canvasx(event.x) / old_scale
        y = self.canvas.canvasy(event.y) / old_scale
        min_scale = min(500 / max(self.image.size), 1)
        max_scale = min(6, 4800 / max(self.image.size))
        self.scale = max(min_scale, min(max_scale, old_scale * (1.25 if event.delta > 0 else 0.8)))
        self.paint()
        self.canvas.xview_moveto((x * self.scale - event.x) / (self.image.width * self.scale))
        self.canvas.yview_moveto((y * self.scale - event.y) / (self.image.height * self.scale))

    def finish(self):
        write_approved(self.job / 'approved.tsv', self.candidates, self.approved)
        self.root.destroy()


if __name__ == '__main__':
    folder = Path(sys.argv[1]).resolve()
    try:
        if not trace_with_progress(folder):
            sys.exit(2)
        Review(folder).root.mainloop()
        sys.exit(0 if (folder / 'approved.tsv').is_file() else 2)
    except Exception as error:
        (folder / 'error.txt').write_text(str(error).encode('ascii', 'replace').decode('ascii'), encoding='ascii')
        sys.exit(1)
