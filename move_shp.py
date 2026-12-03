import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import geopandas as gpd
from shapely.affinity import translate


def shift_shapefile_gui():
    root = tk.Tk()
    root.title("Shift Shapefile")
    root.resizable(False, False)

    input_path = tk.StringVar()
    output_path = tk.StringVar()
    x_offset = tk.StringVar()
    y_offset = tk.StringVar()
    status_text = tk.StringVar(value="Ready")
    work_queue = queue.Queue()

    def browse_input():
        selected_path = filedialog.askopenfilename(
            parent=root,
            title="Select Input Shapefile",
            filetypes=[("Shapefiles", "*.shp"), ("All files", "*.*")],
        )
        if selected_path:
            input_path.set(selected_path)
            source = Path(selected_path)
            output_path.set(str(source.with_name(f"{source.stem}_shifted.shp")))

    def browse_output():
        selected_path = filedialog.asksaveasfilename(
            parent=root,
            title="Save Shifted Shapefile As",
            defaultextension=".shp",
            initialfile=Path(output_path.get()).name if output_path.get() else "",
            filetypes=[("Shapefiles", "*.shp")],
        )
        if selected_path:
            output_path.set(selected_path)

    def shift():
        if not input_path.get():
            messagebox.showerror("Missing input", "Select an input shapefile.", parent=root)
            return
        if not output_path.get():
            messagebox.showerror("Missing output", "Select an output shapefile path.", parent=root)
            return

        try:
            dx = float(x_offset.get())
            dy = float(y_offset.get())
        except ValueError:
            messagebox.showerror("Invalid offset", "Enter valid numbers for both X and Y.", parent=root)
            return

        source = input_path.get()
        destination = output_path.get()
        shift_button.configure(state="disabled")
        status_text.set("Reading shapefile...")
        progress.configure(mode="indeterminate")
        progress.start(10)

        def process_shapefile():
            try:
                work_queue.put(("reading", None))
                gdf = gpd.read_file(source, encoding="UTF-8")
                geometries = gdf.geometry.tolist()
                total = len(geometries)
                work_queue.put(("shifting", total))

                shifted = []
                update_interval = max(1, total // 100)
                for index, geom in enumerate(geometries, start=1):
                    if geom is not None and not geom.is_empty:
                        geom = translate(geom, xoff=dx, yoff=dy)
                    shifted.append(geom)
                    if index % update_interval == 0 or index == total:
                        work_queue.put(("progress", index))

                gdf["geometry"] = shifted
                work_queue.put(("writing", None))
                gdf.to_file(destination, encoding="UTF-8")
                work_queue.put(("success", destination))
            except Exception as exc:
                work_queue.put(("error", str(exc)))
            finally:
                work_queue.put(("finished", None))

        threading.Thread(target=process_shapefile, daemon=True).start()

    def update_progress():
        try:
            while True:
                event, value = work_queue.get_nowait()
                if event == "reading":
                    status_text.set("Reading shapefile...")
                elif event == "shifting":
                    progress.stop()
                    progress.configure(mode="determinate", maximum=max(value, 1), value=0)
                    status_text.set(f"Shifting geometries (0/{value})...")
                elif event == "progress":
                    progress.configure(value=value)
                    status_text.set(f"Shifting geometries ({value}/{int(progress.cget('maximum'))})...")
                elif event == "writing":
                    progress.stop()
                    progress.configure(mode="indeterminate")
                    progress.start(10)
                    status_text.set("Writing shapefile...")
                elif event == "success":
                    progress.stop()
                    progress.configure(mode="determinate", value=progress.cget("maximum"))
                    status_text.set("Complete")
                    messagebox.showinfo("Success", f"Saved shifted shapefile to:\n{value}", parent=root)
                elif event == "error":
                    progress.stop()
                    status_text.set("Failed")
                    messagebox.showerror("Error", f"Failed to shift shapefile:\n{value}", parent=root)
                elif event == "finished":
                    shift_button.configure(state="normal")
        except queue.Empty:
            pass
        root.after(100, update_progress)

    frame = ttk.Frame(root, padding=12)
    frame.grid(row=0, column=0, sticky="nsew")
    frame.columnconfigure(1, weight=1)

    ttk.Label(frame, text="Input shapefile:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
    ttk.Entry(frame, textvariable=input_path, width=48).grid(row=0, column=1, sticky="ew", pady=4)
    ttk.Button(frame, text="Browse...", command=browse_input).grid(row=0, column=2, padx=(8, 0), pady=4)

    ttk.Label(frame, text="X shift:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
    ttk.Entry(frame, textvariable=x_offset, width=18).grid(row=1, column=1, sticky="w", pady=4)

    ttk.Label(frame, text="Y shift:").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
    ttk.Entry(frame, textvariable=y_offset, width=18).grid(row=2, column=1, sticky="w", pady=4)

    ttk.Label(frame, text="Output shapefile:").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=4)
    ttk.Entry(frame, textvariable=output_path, width=48).grid(row=3, column=1, sticky="ew", pady=4)
    ttk.Button(frame, text="Browse...", command=browse_output).grid(row=3, column=2, padx=(8, 0), pady=4)

    shift_button = ttk.Button(frame, text="Shift Shapefile", command=shift)
    shift_button.grid(
        row=4, column=1, sticky="e", pady=(12, 0)
    )

    progress = ttk.Progressbar(frame, length=360, mode="determinate")
    progress.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(12, 4))
    ttk.Label(frame, textvariable=status_text).grid(row=6, column=0, columnspan=3, sticky="w")

    root.after(100, update_progress)
    root.mainloop()


if __name__ == "__main__":
    shift_shapefile_gui()
