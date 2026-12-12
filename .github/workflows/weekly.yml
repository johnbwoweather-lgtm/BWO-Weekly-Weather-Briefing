name: Build BWO Weekly Weather Briefing

on:
  schedule:
    # GitHub schedules are in UTC and ignore daylight saving, so there are two lines.
    # The "gate" job runs only the one that matches the season: Saturday 5:30 AM Central.
    - cron: "30 11 * * 6"   # Saturday 5:30 AM CST (winter)
    - cron: "30 10 * * 6"   # Saturday 5:30 AM CDT (summer)
    # Keep-alive: GitHub pauses schedules after 60 days without repository activity.
    - cron: "0 12 1 * *"
  workflow_dispatch: # adds a "Run workflow" button on the Actions tab

permissions:
  contents: write
  pages: write
  id-token: write

concurrency:
  group: weekly
  cancel-in-progress: false

jobs:
  gate:
    runs-on: ubuntu-latest
    outputs:
      run: ${{ steps.check.outputs.run }}
    steps:
      - id: check
        run: |
          if [ "${{ github.event_name }}" != "schedule" ]; then echo "run=true" >> "$GITHUB_OUTPUT"; exit 0; fi
          ZONE=$(TZ=America/Chicago date +%Z)
          case "${{ github.event.schedule }}" in
            "30 11 * * 6") WANT=CST ;;
            "30 10 * * 6") WANT=CDT ;;
            *) WANT=none ;;
          esac
          echo "Chicago is on $ZONE; this schedule line is for $WANT"
          if [ "$ZONE" = "$WANT" ]; then echo "run=true"; else echo "run=false"; fi >> "$GITHUB_OUTPUT"

  build:
    needs: gate
    if: needs.gate.outputs.run == 'true'
    runs-on: ubuntu-latest
    timeout-minutes: 20
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
      - run: pip install --quiet pillow
      - name: Install fonts for the forecast cards
        run: sudo apt-get install -y --no-install-recommends fonts-dejavu-core || echo "::warning::could not install fonts"
      - name: Keep last week's deck as a fallback
        run: |
          mkdir -p site
          OWNER="${GITHUB_REPOSITORY_OWNER,,}"
          SITE="https://${OWNER}.github.io/${{ github.event.repository.name }}"
          for f in WWO_Weekly.pptx status.json; do
            curl -fsSL "$SITE/$f" -o "site/$f" || echo "no previous $f yet"
          done
      - name: Build this week's deck
        run: python3 scripts/wwo_weekly.py WWO_Weekly_template.pptx site || echo "::warning::Deck could not be built; last week's deck kept"
      - uses: actions/upload-pages-artifact@v3
        with:
          path: site

  deploy:
    needs: build
    runs-on: ubuntu-latest
    environment:
      name: github-pages
      url: ${{ steps.deployment.outputs.page_url }}
    steps:
      - id: deployment
        uses: actions/deploy-pages@v4

  keepalive:
    if: github.event.schedule == '0 12 1 * *'
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - run: |
          git config user.name "github-actions[bot]"
          git config user.email "41898237+github-actions[bot]@users.noreply.github.com"
          git commit --allow-empty -m "Monthly keep-alive"
          git push
