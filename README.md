# sheetmill

`sheetmill` installs the sheetmill packages, a set of pure-Python tools for working with Excel
files. It contains no code of its own; each package is imported under its own name.

```bash
pip install sheetmill
```

That installs four packages:

- [xlformat](https://github.com/sheetmill/xlformat): applies Excel number formats to values and
  returns the text Excel displays ([PyPI](https://pypi.org/project/xlformat/),
  [documentation](https://xlformat.readthedocs.io)).
- [xlrecalc](https://github.com/sheetmill/xlrecalc): recalculates Excel workbooks in pure Python
  and writes the results back as cached values ([PyPI](https://pypi.org/project/xlrecalc/),
  [documentation](https://xlrecalc.readthedocs.io)).
- [sheetmosaic](https://github.com/sheetmill/sheetmosaic): renders workbooks as HTML, Markdown
  and terminal text, showing what Excel shows; published as `sheetpeek` up to 0.9.0
  ([PyPI](https://pypi.org/project/sheetmosaic/),
  [documentation](https://sheetmosaic.readthedocs.io)).
- [xlcraft](https://github.com/sheetmill/xlcraft): edits existing xlsx files as Excel makes the
  same edits, losing nothing, with formula results recomputed
  ([PyPI](https://pypi.org/project/xlcraft/), [documentation](https://xlcraft.readthedocs.io)).

For sheetmosaic's styled terminal output, which uses [rich](https://pypi.org/project/rich/),
install the `rich` extra:

```bash
pip install "sheetmill[rich]"
```

Each package also installs and works on its own.

## How results are checked

Some of the packages' expected results are captured from Excel. The
[capture job format](https://github.com/sheetmill/sheetmill/blob/main/docs/capture-jobs.md)
describes the jobs that make those captures: the operations done to Excel, the results they
give, and the machine record a capture keeps, so that anyone can repeat them.

## Security

To report a security problem, see
[SECURITY.md](https://github.com/sheetmill/sheetmill/blob/main/SECURITY.md).

## License

MIT.
