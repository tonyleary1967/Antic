# Antic web site (preview)

A first look at what the public Antic site could be. Plain HTML, CSS and a little JavaScript, no build step.

- Pages: `index.html` (home), `features.html`, `demo.html`, `pricing.html`, `about.html`, `contact.html`. Shared `site.css` and `site.js`.
- The demo video: `node tools/demo/record.js http://localhost:8321` (with the `tacheter-addin` preview running) writes `demo/Antic demo.webm`. Copy it to `website/assets/antic-demo.webm`, which isn't in git because it's large. The poster is `website/assets/antic-demo-poster.jpg`, a frame from the recording.
- `tools/serve.ps1` answers Range requests in pieces of at most 4 MB, so the video streams without tying the server up.
- Run it on this PC: the `antic-website` entry in `.claude/launch.json` (`tools/serve.ps1 -Root website -Start /index.html`, port 8323), then open http://localhost:8323/.
- The charts and figures are illustrative, not from a real business, and say so.
- Not done yet: real prices, a contact address and a working form, the domain, screenshots of the real panel, a privacy notice and terms.
