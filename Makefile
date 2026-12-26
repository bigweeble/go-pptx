PY := .reference/venv/bin/python
PIP := .reference/venv/bin/pip

# python-pptx 1.0.2. Fetching by commit needs the full hash.
REF := 278b47b1dedd5b46ee84c286e77cdfb0bf4594be

.PHONY: test venv reference clean

test:
	go test ./...

reference:
	@test -d .reference/python-pptx || \
		git clone --depth 1 https://github.com/scanny/python-pptx.git .reference/python-pptx
	@cd .reference/python-pptx && git fetch -q --depth 1 origin $(REF) && git checkout -q $(REF)

venv: reference
	@test -d .reference/venv || python3 -m venv .reference/venv
	$(PIP) install -q ./.reference/python-pptx \
		lxml==6.1.1 pillow==11.3.0 xlsxwriter==3.2.9 openpyxl==3.1.5
	@$(PY) -c "import pptx; print('python-pptx', pptx.__version__)"

clean:
	rm -rf .reference/venv
