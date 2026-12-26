"""Runs one python-pptx workload: the counterpart of main.go.

Prints its time in milliseconds, then the peak memory of any worker processes in
bytes. Workers are processes, not threads, because the GIL would otherwise run
one job at a time.
"""

import multiprocessing
import os
import resource
import sys
import time

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches


def build(slides, path):
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for i in range(slides):
        shapes = prs.slides.add_slide(blank).shapes
        box = shapes.add_textbox(Inches(1), Inches(0.3), Inches(8), Inches(1))
        box.text_frame.text = "Slide %d" % i
        table = shapes.add_table(5, 4, Inches(1), Inches(1.5), Inches(8), Inches(2)).table
        for r in range(5):
            for c in range(4):
                table.cell(r, c).text = "%d,%d" % (r, c)
        data = CategoryChartData()
        data.categories = ["A", "B", "C"]
        data.add_series("S", (1, 2, 3))
        shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(4), Inches(8), Inches(3), data
        )
    prs.save(path)


def resave(slides, path):
    Presentation(os.path.join(os.path.dirname(path), "input.pptx")).save(path)


def job(args):
    workload, slides, folder = args
    pid = os.getpid()
    {"build": build, "resave": resave}[workload](slides, os.path.join(folder, "py-%d.pptx" % pid))
    peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return pid, peak * (1 if sys.platform == "darwin" else 1024)


if __name__ == "__main__":
    workload, slides, jobs, workers, folder = sys.argv[1:]
    slides, jobs, workers = int(slides), int(jobs), int(workers)
    work = [(workload, slides, folder)] * jobs
    peaks = {}
    start = time.perf_counter()
    if workers == 1:
        for item in work:
            job(item)
    else:
        # Starting the pool is not timed: a server keeps its workers running.
        with multiprocessing.get_context("spawn").Pool(workers) as pool:
            pool.map(job, [("build", 1, folder)] * workers * 4, chunksize=1)
            start = time.perf_counter()
            for pid, peak in pool.imap_unordered(job, work):
                peaks[pid] = max(peak, peaks.get(pid, 0))
            elapsed = time.perf_counter() - start
    if workers == 1:
        elapsed = time.perf_counter() - start
    print(elapsed * 1000)
    print(sum(peaks.values()))
