# Nokia Ideathon 2026: submission kit

Form: https://forms.cloud.microsoft/e/7wPH1DWyCq
Deck: `TunnelLifeline_TeamBackscatter.pptx`. Email it to your faculty coordinator after you upload it.

## Form answers

| # | Field | Answer |
|---|---|---|
| 1 | Idea Title | TunnelLifeline: Fibre-Optic Sensing for Tunnel Collapse Warning, Location and Survivor Communication |
| 2 | College Full Name | SRM Institute of Science and Technology |
| 3 | College Location | Kattankulathur, Chengalpattu District, Tamil Nadu 603203 |
| 4 | Idea Focus Area(s) | Fibre Sensing (also AI) |
| 5 | Submitted/shared earlier? | No |
| 6 | Idea Presentation | Upload `TunnelLifeline_TeamBackscatter.pptx` |
| 7/10 | Team Members (size 3) | Garvit Gupta, RA2411004010487, ECE · Venkat Karthik, RA2411004010437, ECE · Naman Gautam, RA2411004010454, ECE |
| 8 | Team Name | Team Backscatter |
| 9 | Team Lead Contact Email | garvit.gupta.rk@gmail.com |

**One-line pitch (if the form has a description box):**
Every tunnel under construction already runs a fibre cable. TunnelLifeline turns that fibre into thousands of vibration sensors (Distributed Acoustic Sensing + edge AI). It warns of rock failure before a collapse, pinpoints the collapse to about 10 m when it happens, and lets trapped workers send a simple knock code ("4 alive, need water") that AI decodes for rescuers. No powered devices go inside the tunnel.

## Email to faculty coordinator

**To:** harisudk@srmist.edu.in (Dr. K. Harisudha, ECE)
**Subject:** Nokia Ideathon 2026: Idea Submission – Team Backscatter (TunnelLifeline)

> Respected Ma'am,
>
> We have submitted our idea for Nokia Ideathon 2026 through the registration form. Please find our presentation attached.
>
> Idea: TunnelLifeline, a fibre-optic sensing system for tunnel collapse warning, location and survivor communication
> Focus Area: Fibre Sensing (with AI)
> Team: Team Backscatter
> - Garvit Gupta (RA2411004010487), Team Lead
> - Venkat Karthik (RA2411004010437)
> - Naman Gautam (RA2411004010454)
>
> Kindly let us know if any changes are needed.
>
> Thank you,
> Garvit Gupta
> garvit.gupta.rk@gmail.com

## Rebuilding the deck

```bash
npm install pptxgenjs react-icons react react-dom sharp   # in any folder
NODE_PATH=<that folder>/node_modules node deck/build.js <path to pptx skill>/scripts/apply_theme.js
```
Or simply edit the .pptx in PowerPoint.
