---
name: record-browser-gif
description: Optional utility for recording browser or Web UI interaction demos as optimized local GIFs using browser automation, Playwright Videos, or screenshot sequences and the bundled `encode_gif.py` encoder. Use when asked to make, record, or generate a GIF demonstrating a browser workflow.
---

# Record browser GIF

Optional helper for producing a short, accurate local GIF demonstrating a browser or Web UI workflow. Use the available browser-control workflow when present (enabling [Playwright Videos](https://playwright.dev/docs/videos) for continuous capture when supported), or capture a screenshot sequence, then encode with the bundled `scripts/encode_gif.py` script.

GIF recordings are **optional**—use them when asked to create a visual demo or when a recording clarifies a complex UI interaction. Never commit raw video or large GIFs into a git branch; share or attach the finished GIF outside the branch (for example, by uploading directly in the GitHub PR UI).

## Recording principles

- Keep recording truthful: state whether the demo ran against a local built server, dev server, fixture, or live model (`FORWORK_API_KEY` or configured credentials). Never substitute fixtures when asked for a real-model demo; report missing credentials instead.
- Use one isolated run per storyboard—do not splice frames from separate runs.
- Never read, echo, or display credential values, personal data, or unrelated tabs.
- Store scripts, raw video, QA frames, and output GIFs under a gitignored directory such as `.playwright-mcp/`.

## Stage the application

1. Build the tree you want to demonstrate (for example, `pnpm run build && pnpm run build:web`) or launch the Web dev server (`pnpm run dev:web` / `pnpm forwork web --patch apps/web/tests/pin-browse-picker.overlay.yml` when automating the directory picker).
2. Use a fresh scratch `DSH_HOME`, workspace, and isolated browser context/profile so persisted state does not skew the demo.
3. Stop any background server by PID when finished.

## Record the flow

### Capture video

Set `viewport` and `recordVideo.size` to the same dimensions (otherwise Playwright scales video to 800×800):

```js
import { createRequire } from 'node:module'
import { join } from 'node:path'

const { chromium } = createRequire(join(repo, 'apps/web/package.json'))('playwright')
const browser = await chromium.launch()
const size = { width: 1440, height: 900 }
const context = await browser.newContext({
  viewport: size,
  recordVideo: { dir: join(runDir, 'videos'), size },
})
try {
  const page = await context.newPage()
  const video = page.video()
  // Navigate and exercise the workflow here.
  await context.close()
  await video.saveAs(join(runDir, 'demo.webm'))
} finally {
  await context.close()
  await browser.close()
}
```

Await `context.close()` before calling `video.saveAs()`. Aim for three to six meaningful states, waiting on semantic locators or observable DOM markers rather than fixed sleeps.

### Screenshot capture

When video is unavailable or a storyboard works better, save three to six same-dimension screenshots in one run directory (`00-initial.png`, `01-typed.png`, ...).

## Encode the GIF

Requires `python3`, `ffmpeg`, and `ffprobe`. If any binary is missing, report it instead of installing without authorization.

From video:

```sh
python3 .agents/skills/record-browser-gif/scripts/encode_gif.py \
  /absolute/path/to/demo.webm \
  /absolute/path/to/demo.gif \
  --start 2 --end 32 --speed 2 --final-hold 3 \
  --fps 10 --max-width 1200 --colors 128
```

From screenshots:

```sh
python3 .agents/skills/record-browser-gif/scripts/encode_gif.py \
  /absolute/path/to/frames /absolute/path/to/demo.gif \
  --durations 1.5,1.5,1.5,3.5 --fps 10 --max-width 1200 --colors 128
```

`--start` and `--end` trim one continuous interval in seconds; `--speed` changes playback speed (note the speed beside the demo if >1×). To reduce file size (e.g., to stay under 5 MiB), lower `--max-width`, then `--colors` or `--fps` while keeping text legible. Pass `--force` only when intentionally overwriting an existing output path.

## Verify the output

1. Inspect the encoder's JSON summary (path, dimensions, frame count, duration, byte size).
2. Visually inspect the encoded GIF (or decode representative frames with `ffmpeg`) to confirm legibility, transitions, final hold, and absence of sensitive content.
3. Run `git status --short` to confirm all scratch artifacts and the GIF remain under ignored paths.
4. Return the absolute GIF path and note whether the recording used a live model, dev/built server, or fixture.

Encoder unit tests: `python3 -m unittest discover -s .agents/skills/record-browser-gif/scripts -p 'test_*.py' -v` (requires `ffmpeg`/`ffprobe`; not run in CI).
