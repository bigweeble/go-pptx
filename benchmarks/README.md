# Benchmarks

The same workloads in go-pptx (`main.go`) and python-pptx 1.0.2 (`bench.py`).
Each slide has a text box, a 5x4 table and a column chart. From the repository
root:

```
make venv
.reference/venv/bin/python benchmarks/run.py
```

## Results

Apple M4 Max, macOS 26.7, Go 1.26.6, Python 3.9.6. Median of 3 to 15 runs, each in
a new process. "Ratio" is python-pptx divided by go-pptx, so above 1 favours
go-pptx.

| Workload | go-pptx | python-pptx | Ratio | go-pptx memory | python-pptx memory | Ratio |
|---|---|---|---|---|---|---|
| Start, build 1 slide, exit | 9 ms | 112 ms | 13.1x | 11 MB | 36 MB | 3.2x |
| Build 20 slides | 17 ms | 51 ms | 3.0x | 16 MB | 38 MB | 2.3x |
| Build 100 slides | 67 ms | 272 ms | 4.1x | 31 MB | 45 MB | 1.5x |
| Build 500 slides | 375 ms | 2529 ms | 6.7x | 90 MB | 79 MB | 0.9x |
| Open and save 100 slides | 47 ms | 55 ms | 1.2x | 27 MB | 45 MB | 1.7x |
| Build 200 decks of 20 slides, 8 at once | 541 ms | 1265 ms | 2.3x | 87 MB | 534 MB | 6.2x |

## Reading them

- **Opening and saving is nearly even.** python-pptx's XML work is done in C by
  lxml.
- **Memory depends on deck size.** Python starts from a larger base, so
  go-pptx's advantage is biggest on small decks and gone by 500 slides.
- **The last row is the server case.** Go shares one process between jobs.
  python-pptx runs in 8 worker processes, because threads would share one core.
  Its memory is the sum of each process's peak, which counts shared pages more than
  once, so treat it as an upper estimate. Go is limited to 8 cores to match.
- Single-job Go runs can use other cores for garbage collection.
- The first row includes starting the program. The others time only the work.
