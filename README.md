# BWO Weekly Weather Briefing

Builds the weekly briefing deck every **Saturday at 5:30 AM Central** from `WWO_Weekly_template.pptx`,
swapping in the current NOAA/NWS maps, NWS 7-day forecasts and today's date.

- **Download:** https://johnbwoweather-lgtm.github.io/BWO-Weekly-Weather-Briefing/WWO_Weekly.pptx
- **Status page:** https://johnbwoweather-lgtm.github.io/BWO-Weekly-Weather-Briefing/
- **Build now:** Actions → Build BWO Weekly Weather Briefing → Run workflow
- **Change forecast towns:** edit `TOWNS` near the top of `scripts/wwo_weekly.py`
- **Change the slides:** replace `WWO_Weekly_template.pptx` (keep the same pictures in place, or tell the script which picture to swap)

If a map can't be downloaded, that slide keeps last week's picture and it's listed on the status page.
The Days 3–7 hazards slide uses the image built by the dailyhazardmap project.
