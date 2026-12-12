# The Technology of Luxury: panelist confirmation page

One self-contained page: `index.html`. It needs no build step and no internet libraries.

## Publish on GitHub Pages
1. Create a repository and upload `index.html` to it.
2. Settings → Pages → Source: "Deploy from a branch", branch `main`, folder `/ (root)`.
3. The page goes live at `https://<your-username>.github.io/<repository-name>/` after a minute or two.

## Font
The page uses Riviera Nights Light. It looks for `RivieraNights-Light.otf` next to `index.html`.
That font is licensed; only add it to a public repository if you hold a license that allows web use.
Without it, the page falls back to Arial.

## Not connected yet
The form does not send or save answers yet. The Google Sheet and the emails come next.
