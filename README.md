# stvemillertime.github.io

Publications, conference presentations, and other public work by Steve Miller.
Live at <https://stvemillertime.github.io/>.

## Adding an item

Everything on the page comes from one file: [`_data/works.yml`](_data/works.yml).

1. If there is a PDF to keep as a backup, put it in [`pdfs/`](pdfs/).
2. Add an entry to `_data/works.yml` (order in the file does not matter; the page is one list, newest first).
3. Commit and push. GitHub rebuilds the page in about a minute.

```yaml
- title: "Title of the work"
  date: 2024-05-17               # used for sorting and the year heading
  venue: Publisher or event      # shown prominently; keep it short
  kind: Report                   # Report, Paper, Talk, Podcast, Book...
  url: https://example.com/post  # original source; the title links here
  pdf: 2024-05-17-my-post.pdf    # file name inside pdfs/
```

Optional fields:

| Field | Purpose |
| --- | --- |
| `when` | Set when the exact day is unknown: `"2017"` shows the year only, `"April 2019"` shows `2019-04` |
| `kind` | Short label such as `Blog`, `Report`, `Talk`, `Podcast`, `Panel` |
| `authors` | Bylined authors, for pieces you contributed to but did not byline. Kept for reference only; the page shows "Contributor" |
| `role` | e.g. `Foreword`, `Contributor` |
| `coauthors` | List of names: `[Jane Doe, John Roe]`. Names are kept for reference only; the page shows "Contributor" |
| `subtitle` | Second line under the title |
| `video` | YouTube or other recording link |
| `slides` | Slide deck file name inside `pdfs/` |
| `links` | Extra links: a list of `label` / `url` pairs |

The title links to `url`; if there is no `url` it links to `video`, then to the PDF.
List each work once. If a piece has several copies, pick one PDF and one `url`.

## Layout

- `index.html`: the page template
- `_includes/work.html`: how a single entry is drawn
- `assets/style.css`: styling
- `_config.yml`: name, one-line description, profile links
