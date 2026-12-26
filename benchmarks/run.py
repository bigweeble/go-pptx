"""Compares go-pptx with python-pptx. From the repository root:

    make venv
    .reference/venv/bin/python benchmarks/run.py

Every sample is a new process. Tables show the median of several samples.
"""

import os
import platform
import statistics
import subprocess
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
WORKERS = 8


def sample(command):
    """Return (time in the workload, time for the whole process, peak bytes)."""
    start = time.perf_counter()
    process = subprocess.Popen(command, stdout=subprocess.PIPE, text=True)
    output = process.stdout.read().split()
    _, status, usage = os.wait4(process.pid, 0)
    wall = (time.perf_counter() - start) * 1000
    process.returncode = status
    if status != 0:
        sys.exit("failed: %s" % " ".join(command))
    peak = usage.ru_maxrss * (1 if sys.platform == "darwin" else 1024)
    workers = float(output[1]) if len(output) > 1 else 0
    return float(output[0]), wall, peak + workers


def main():
    with tempfile.TemporaryDirectory() as folder:
        binary = os.path.join(folder, "bench-go")
        subprocess.run(["go", "build", "-o", binary, HERE], check=True)
        programs = [[binary], [sys.executable, os.path.join(HERE, "bench.py")]]

        def compare(workload, slides, jobs=1, workers=1, samples=7):
            tail = [workload, str(slides), str(jobs), str(workers), folder]
            sample(programs[0] + tail), sample(programs[1] + tail)  # warm the disk cache
            runs = [[], []]
            for _ in range(samples):
                for i, program in enumerate(programs):
                    runs[i].append(sample(program + tail))
            return [[statistics.median(col) for col in zip(*r)] for r in runs]

        # Both libraries resave the same python-pptx deck.
        script = "import sys; sys.path.insert(0, sys.argv[1]); import bench; bench.build(100, sys.argv[2])"
        subprocess.run(
            [sys.executable, "-B", "-c", script, HERE, os.path.join(folder, "input.pptx")], check=True
        )

        print("%s, %s, Python %s\n" % (platform.platform(), platform.machine(), platform.python_version()))
        print("| Workload | go-pptx | python-pptx | Ratio | go-pptx memory | python-pptx memory | Ratio |")
        print("|---|---|---|---|---|---|---|")

        def row(name, go, py, column):
            print("| %s | %.0f ms | %.0f ms | %.1fx | %.0f MB | %.0f MB | %.1fx |" % (
                name, go[column], py[column], py[column] / go[column],
                go[2] / 1e6, py[2] / 1e6, py[2] / go[2]), flush=True)

        row("Start, build 1 slide, exit", *compare("build", 1, samples=15), column=1)
        row("Build 20 slides", *compare("build", 20, samples=15), column=0)
        row("Build 100 slides", *compare("build", 100), column=0)
        row("Build 500 slides", *compare("build", 500, samples=3), column=0)
        row("Open and save 100 slides", *compare("resave", 100), column=0)
        row("Build 200 decks of 20 slides, %d at once" % WORKERS,
            *compare("build", 20, 200, WORKERS, samples=5), column=0)


if __name__ == "__main__":
    main()
