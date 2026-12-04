# PowerPoint Live Plots

Put an interactive HTML plot (hover, search, zoom) inside a PowerPoint slide.

- **The plot lives inside the .pptx.** Its HTML is compressed and saved in the slide's add-in frame, so moving or emailing the deck carries it along. Nothing is uploaded.
- **The viewer is a small public page** at <https://jay2owe.github.io/powerpoint-live-plots/viewer/>. It holds no data and has no certificate to renew.
- **Each computer needs a one-time install.** On a computer without it, the slide shows a still image of the plot instead.

## Install (once per Windows computer)

Double-click `Install Live Plots.cmd` (keep `manifest.xml` beside it), then quit and reopen PowerPoint.
Remove with `"Install Live Plots.cmd" /uninstall`.

## Add a plot

**In PowerPoint:** Insert > My Add-ins > Developer Add-ins > **Live plot**, then click **Choose an HTML plot**. Hover the frame in Normal view to replace or remove it.

**From the command line:**

```
python liveplots.py embed "deck.pptx" --slide 4 --html "plot.html" [--box LEFT TOP WIDTH HEIGHT] [--out new.pptx]
python liveplots.py read "deck.pptx"     # list and verify the plots inside a deck
```

`embed` also renders a still image of the plot with Microsoft Edge, which shows where the add-in is not installed.

## Limits

- The plot must be one self-contained HTML file. Anything it loads from the web needs internet access during the talk.
- Windows desktop PowerPoint only for the installer. Mac and PowerPoint on the web need their own sideloading.
- The viewer loads from the web, so plan on internet access while presenting. It also keeps an offline copy after first use, but opening with no connection at all has not been tested.
- Plots taller or wider than their frame are shrunk to fit, down to half size.
- With Presenter View on a single screen, the presenter's preview of the slide is not interactive; use the plot on the audience screen (or turn Presenter View off).
