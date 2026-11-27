# Slyde

Slyde reviews PowerPoint presentations and builds a new, editable PowerPoint. It writes `report.md` with prioritized fixes and `corrected_deck.pptx` with a shorter version tailored to the selected presentation type. The current rewrite selects statements and visuals from the source deck and applies the measurable fixes. It usually produces five slides and can use fewer for a short time limit.

## Setup

Use Python 3.10 or later. From `tries/slyde/`, run these commands to create an isolated Python environment and install the PowerPoint and YAML libraries. The measurable checks run locally and need no API key.

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

On Windows PowerShell, use `.venv\Scripts\Activate.ps1` in place of the `source` command.

## Try it

From `tries/slyde/` with the environment active, analyze the three-slide team update and open `report.md` and `corrected_deck.pptx`. The team update uses fictional data.

```bash
python slyde.py samples/small_sample.pptx --type meeting --audience "team leads" --goal "choose a pilot owner" --minutes 5
```

To try a longer teaching deck and keep the first pair of files, choose different output filenames.

```bash
python slyde.py samples/introduction_to_open_science.pptx --type training --minutes 45 --report open_science_report.md --deck-output open_science_revised.pptx
```

The 40-slide *Introduction to Open Science* deck comes from ZBW’s Open Economics Guide and is included as published. Its slide 2 covers licensing and third-party material. [Publisher and downloads](https://openeconomics.zbw.eu/en/teaching/)

## Browser preview

The Vercel deployment serves an upload page for the same reviewer. Choose a `.pptx` of up to 3.9 MB, select its presentation type, and click **Review and rebuild**. You can enter an audience, a goal, and a time limit. The results offer **Download revised PowerPoint** and **Download report**. [Open Slyde](https://slyde-lake.vercel.app/)

Use the command line for larger decks such as the Open Science sample. The online analyzer processes the file during the request. This version requires no Gemini API key.

The revised deck uses short source statements, speaker notes, a consistent widescreen design, and simple editable diagrams. It can rebuild a suitable source bar, column, or line chart with its original data and reuse selected embedded images. It condenses the original, so review the chosen excerpts and fill any `[ADD: …]` prompts before presenting. The report includes a summary of the changes.

## Edit the review rules

`rubrics/general.yaml` defines the base rules. The available type names for `--type` match the other filenames without `.yaml`. Choose `general` when you are unsure. A rule in a type file replaces a general rule with the same `id`. Type labels come from the YAML and appear in the browser dropdown.

The `revision` section names the five slide roles and sets the closing placeholder for that type. The optional `evidence_slot` chooses which of the middle slides carries an editable source chart.

Edit `check.limit` to change a threshold. For example, the `bullet-load` rule in `meeting.yaml` gives feedback when a slide has more than four bullets. Each rule also has a severity, an explanation, and a suggested fix. The numerical thresholds are starting points that you can adjust for your audience and format. Rules with `check.kind` set to `semantic` contain questions for the planned AI review.

## How to read the measurements

Words per visual divides the slide’s word count by its total number of counted visuals. Font sizes include settings inherited from the layout or slide master. PowerPoint can shrink text to fit, so the displayed size can differ from the stored size.

Title classification uses a simple English-language estimate. The analyzer counts slide text in text boxes, placeholders, grouped shapes, and table cells. Text embedded in images, charts, and SmartArt needs separate inspection. The diagram count includes SmartArt and groups of PowerPoint drawing shapes, so some decorative groups may count and ungrouped drawings may be missed.

## Project files

- `slyde.py` reads the command-line options and writes the report.
- `analyzer.py` finds the slide content and calculates the measurements.
- `rubric.py` loads the YAML and applies the measured checks.
- `generator.py` builds the revised PowerPoint, charts, and speaker notes.
- `rubrics/` contains the general guidelines and the rules for each presentation type.
- `public/` contains the upload page, its styles, and the code for showing the report.
- `api/analyze.py` runs the analyzer for browser uploads.
- `vercel.json` configures the browser deployment.
- `samples/` contains the two presentations you can try.
- `tests/` checks the analyzer and runs the CLI on a sample.

## Run the tests

From `tries/slyde/` with the environment active, run Python’s built-in test runner.

```bash
python -m unittest discover -s tests -v
```
