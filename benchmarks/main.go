// Command benchmarks runs one go-pptx workload and prints its time in
// milliseconds. run.py runs it beside the same workloads in python-pptx.
package main

import (
	"fmt"
	"log"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"sync"
	"time"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

func main() {
	if len(os.Args) != 6 {
		log.Fatal("usage: benchmarks build|resave SLIDES JOBS WORKERS DIR")
	}
	slides, jobs, workers := atoi(os.Args[2]), atoi(os.Args[3]), atoi(os.Args[4])
	dir := os.Args[5]
	if workers > 1 {
		// Python gets one core for each worker process, so Go gets the same.
		runtime.GOMAXPROCS(workers)
	}

	job := func(worker int) error {
		return build(slides, filepath.Join(dir, fmt.Sprintf("go-%d.pptx", worker)))
	}
	if os.Args[1] == "resave" {
		job = func(worker int) error {
			prs, err := pptx.Open(filepath.Join(dir, "input.pptx"))
			if err != nil {
				return err
			}
			return prs.Save(filepath.Join(dir, fmt.Sprintf("go-%d.pptx", worker)))
		}
	}

	start := time.Now()
	queue := make(chan struct{}, jobs)
	for range jobs {
		queue <- struct{}{}
	}
	close(queue)
	var wg sync.WaitGroup
	for worker := range workers {
		wg.Add(1)
		go func() {
			defer wg.Done()
			for range queue {
				if err := job(worker); err != nil {
					log.Fatal(err)
				}
			}
		}()
	}
	wg.Wait()
	fmt.Println(float64(time.Since(start).Microseconds()) / 1000)
}

// build writes a deck whose slides each hold a text box, a 5x4 table and a
// column chart. bench.py builds the same one.
func build(slides int, path string) error {
	prs, err := pptx.New()
	if err != nil {
		return err
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		return err
	}
	blank, err := layouts.At(6)
	if err != nil {
		return err
	}
	for i := range slides {
		slide, err := prs.Slides().Add(blank)
		if err != nil {
			return err
		}
		box := slide.Shapes().AddTextbox(
			util.Inches(1), util.Inches(0.3), util.Inches(8), util.Inches(1))
		box.SetText(fmt.Sprintf("Slide %d", i))

		frame, err := slide.Shapes().AddTable(5, 4,
			util.Inches(1), util.Inches(1.5), util.Inches(8), util.Inches(2))
		if err != nil {
			return err
		}
		table, err := frame.Table()
		if err != nil {
			return err
		}
		for r := range 5 {
			for c := range 4 {
				cell, err := table.Cell(r, c)
				if err != nil {
					return err
				}
				cell.SetText(fmt.Sprintf("%d,%d", r, c))
			}
		}

		data := pptx.NewChartData()
		for _, category := range []string{"A", "B", "C"} {
			data.AddCategory(category)
		}
		data.AddSeriesFloats("S", []float64{1, 2, 3})
		if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
			util.Inches(1), util.Inches(4), util.Inches(8), util.Inches(3), data); err != nil {
			return err
		}
	}
	return prs.Save(path)
}

func atoi(s string) int {
	n, err := strconv.Atoi(s)
	if err != nil {
		log.Fatal(err)
	}
	return n
}
