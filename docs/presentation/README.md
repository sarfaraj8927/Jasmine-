# Dissertation presentation (Beamer + editable PowerPoint)

12-slide, 16:9 IEEE-style academic Beamer deck for Jasmine Sultana's
M.Tech dissertation, *Joint Logical Decisions in Bivariate Bicycle Blocks*
(Vidyasagar University). The deck follows the IEEE-style sequence
title, introduction, literature review and gap, motivation and research
questions, proposed framework, theoretical and experimental results,
conclusion, references and closing thanks, with VU palette and logo.

- `main.tex` — slide source (exactly 12 frames, 16:9, VU palette + logo).
- `main.pdf` — compiled deck (12 pages).
- `main.pptx` — editable PowerPoint version of the same 12 slides: all
  titles, body text, cards, pills, the 12-qubit grid, the slide-9 policy
  table, the references, and the closing panel are native PowerPoint
  text/shapes/tables (not flattened slide images). Only the four data
  figures and the VU logo are embedded images, intact from the Beamer deck.
- `make_pptx.py` — regenerates `main.pptx` from the same content/design
  (figure PDFs in `figs/` are rendered to PNG and embedded).
- `slide_blog.tex` / `slide_blog.pdf` — slide-by-slide technical
  companion for reading and presenting the deck (5-page A4 PDF, built
  from the LaTeX source).
- `make_talk_figs.py` — regenerates the presentation-optimised figures from
  the committed `results/*.json`.
- `figs/` — generated vector PDFs used in the slides: `talk_rq1`,
  `talk_rulec`, `talk_calibration`, `talk_spacetime`.

## Build

```sh
cd docs/presentation
tectonic main.tex
tectonic slide_blog.tex
python3 make_pptx.py   # editable PowerPoint deck -> main.pptx
```

Regenerate the figures from the repository root:

```sh
python3 docs/presentation/make_talk_figs.py
```

## Slide outline

1. Title
2. I. Introduction to the Problem
3. II. Literature Review and Research Gap
4. III. Motivation and Research Questions
5. IV. Proposed Framework for Solving the Questions
6. V. Theoretical Results and Analysis: Decision-Rule Optimality
7. V-A. Experimental Results and Analysis: Failure Bursts
8. V-B. Experimental Results and Analysis: Rule C Evaluation
9. V-C. Experimental Results and Analysis: Calibration and Escalation
10. V-D. Experimental Results and Analysis: Repeated Rounds
11. VI. Conclusion and Future Work
12. References and Acknowledgements (selected references and Thank You / Q&A)
