# Weekly paper digest

Every Friday, searches top-tier journals/conferences (via [OpenAlex](https://openalex.org))
and preprint servers (arXiv, optionally bioRxiv/medRxiv) for your topics, ranks the
results by relevance to your research with a local model, builds an Excel spreadsheet,
and delivers it to you. Runs for free on GitHub Actions — no paid services, no API keys
required.

## Setup — no GitHub experience needed

Everything happens in your web browser; nothing is installed on your computer.
GitHub is a free website that stores files and can run small programs on a schedule —
that's all we use it for.

1. **Get a GitHub account** (free) at [github.com/signup](https://github.com/signup) if
   you don't have one. Use an email address you read — that's where the digests go.
2. **Put the tool in your account.** Either way works:

   **A. One click (if you have the link).** Open
   [github.com/AmirTEbi/weekly-paper-digest-template](https://github.com/AmirTEbi/weekly-paper-digest-template),
   click the green **Use this template** → **Create a new repository**, give it any name
   (e.g. `paper-digest`), choose **Private**, click **Create repository**.

   **B. From this folder (if someone sent you these files).**
   1. Go to [github.com/new](https://github.com/new), name the repository
      (e.g. `paper-digest`), choose **Private**, leave every checkbox unticked, click
      **Create repository**.
   2. On the page that opens, click the link **uploading an existing file**.
   3. Show hidden files on your computer so the `.github` folder is visible
      (Mac: in Finder press `Cmd` + `Shift` + `.`; Windows: Explorer → View → Show →
      Hidden items).
   4. Open this folder, select **everything** in it (`.github`, `data`, `config.yaml`,
      `digest.py`, `README.md`, `requirements.txt`, `.gitignore`) and drag it onto the
      upload page. Check the list on the page includes
      `.github/workflows/weekly.yml`.
   5. Click the green **Commit changes** at the bottom.
3. **Open your inbox.** Within a minute GitHub emails you a message titled
   *"Welcome — finish setup in 4 steps"* with direct links for everything below.
   (No email? Open your repository and click **Issues** at the top.)
4. **Get a free AI key.** Open [aistudio.google.com/apikey](https://aistudio.google.com/apikey),
   sign in with a Google account, click **Create API key**, copy the key (starts with
   `AIza`). The free tier is plenty for a weekly digest. This key lets the tool use
   Google's Gemini model to write your search settings and to judge each paper.
5. **Give the key to your repository.** In your repository: **Settings** (top menu) →
   **Secrets and variables** → **Actions** → **New repository secret**. Name:
   `LLM_API_KEY`. Value: paste the key. Click **Add secret**. Secrets are stored
   encrypted; nobody — including you — can read them back afterwards.
6. **Describe your research.** **Actions** (top menu) → **Set up from a description**
   (left list) → **Run workflow** (right side) → write a few sentences about your
   research: field, methods, questions, model systems, anything a colleague would need
   to know to spot papers for you → green **Run workflow**. The AI writes the whole
   search configuration (topics, keywords, venues, relevance criteria) and starts your
   first digest. A summary of what it chose appears on that run's page.
7. **Wait 20–30 minutes**, then check your email: the first digest arrives as a GitHub
   notification with the ranked papers, each with a one-line reason why it matters to
   you; the spreadsheet is attached to a *release* (link in the message). From now on
   a new one arrives **every Friday**.

Later:
- **Add a topic without editing anything:** **Actions** → **Add topic** → **Run
  workflow** → type the topic name and some keywords → **Run workflow**.
- **Change what "relevant" means:** run **Set up from a description** again with a new
  description (it rewrites topics, venues and criteria), or open `config.yaml` (click
  the file name on the repository's front page, then the pencil icon), edit the ★
  blocks and commit. Saving `config.yaml` starts a fresh digest.
- **Skip the AI entirely:** don't add the key. Papers are then ranked by a built-in
  model (no written reasons), and you fill in the ★ blocks of `config.yaml` yourself.
- **Stop it:** delete the repository (**Settings** → bottom of the page) or just ignore
  the emails.

If something goes wrong, the run log is under **Actions**; the last lines usually say
what happened (a typo in `config.yaml` is the usual cause — compare with the examples).

## How you get the digest

**Default — no credentials needed.** Every Friday the workflow attaches the
spreadsheet to a GitHub *release* (`digest-YYYY-MM-DD`) and opens an *issue* with
the ranked summary that @mentions you, so GitHub emails it to your account's
notification address (check github.com/settings/notifications → "Participating").
All past digests stay under *Releases*.

**Optional — real email with attachment.** Add repo secrets `SMTP_USER` and
`SMTP_PASSWORD` (a Gmail address + app password: Google account → Security →
2-Step Verification → App passwords) and the same run emails the sheet to the
`recipients:` list instead. University Microsoft 365 accounts usually can't be used
here: they disable password SMTP ("basic authentication is disabled").

## Setup (once)

1. **Edit `config.yaml`** — topics, venues, relevance queries. Commit and push.
2. **Optional secrets** (repo → Settings → Secrets and variables → Actions):

   | Secret             | Value                                   |
   |--------------------|-----------------------------------------|
   | `OPENALEX_API_KEY` | free key from openalex.org/settings/api; gives the run its own rate budget |
   | `SMTP_USER` / `SMTP_PASSWORD` | only for email delivery, see above |

3. **Test it**: Actions → *Weekly paper digest* → *Run workflow*. Tick *dry_run* to
   build the spreadsheet without publishing (download it from the run's artifacts).
4. **Optional — skip the backlog**: the first real run covers every relevant paper
   from the last 60 days. If you only want papers from now on, run the workflow once
   with *seed* ticked; it records the backlog as seen and publishes nothing.

The schedule is in `.github/workflows/weekly.yml` (`0 7 * * 5` = Friday 07:00 UTC).

## Topics, keywords, recipients

`config.yaml` groups keywords into **topics**. A paper is included if it matches any
keyword of any topic, and the spreadsheet/email show which topics it hit.

- Quoted keyword `'"gene regulatory network"'` → exact phrase (suffix-tolerant, so it
  also matches "networks"; "LLM" won't match "Bellman").
- Unquoted keyword `'causal immun'` → every word must appear somewhere in title/abstract.

Add a topic either by editing the `topics:` block, or from the command line:

```bash
python digest.py add-topic "Liver biology" '"hepatocyte"' 'liver fibrosis'
git commit -am "add topic" && git push
```

Recipients are the `recipients:` list. Push the change; the next run picks it up.

## Relevance ranking

Two stages. First a free local model ranks every candidate (below). Then, if the
`LLM_API_KEY` secret is set, Gemini re-scores the papers that survived against
`research_description` and writes one sentence per paper explaining why it matters
("Why relevant" column, also shown in the email); papers it scores under
`llm.min_relevance` (default 50) are dropped. `llm.max_papers` (default 200) caps how
many papers are sent per run; `llm.model` picks the Gemini model (`gemini-3.8-flash`
by default, `gemini-3.5-flash-lite` is cheaper). If the key is missing or Gemini is
unreachable, the local ranking stands and the digest still goes out.

Each paper's local score (0–100) comes from a cross-encoder reranker
(`Xenova/ms-marco-MiniLM-L-12-v2` via fastembed — free, CPU-only, a few minutes on
the runner). It is scored against every query in `relevance.queries` and keeps the
best score, so a paper only has to fit one facet of your research. The sheets are
sorted by relevance, the "Best-matching query" column says which facet won, and
papers under `min_relevance` are dropped. Scores are bimodal: clearly on-topic
papers land at 60–100, unrelated ones at 0–10, so the default cut of 20 is safe.
Set `min_relevance: 0` to keep everything and only rank; edit the queries (short,
concrete phrases work best) to change what "relevant" means.

## Venues

Each venue is either a name (looked up in OpenAlex, cached in `data/sources.json`)
or `{name: ..., id: S...}` with an explicit OpenAlex source id. The first email
lists any name that didn't match exactly, so you can pin the correct id. Find ids at
`https://api.openalex.org/sources?search=<venue name>`.

## How "new" is decided

Conference proceedings are often indexed weeks after the event, so the venue search
looks back `days_back` (default 60) days, and `data/seen.json` records every paper
already emailed. The Action commits that file back after each run, so you never get
the same paper twice. Preprints look back 7 days.

## Running locally

```bash
pip install -r requirements.txt
python digest.py --dry-run            # spreadsheet only → data/digest-<date>.xlsx
SMTP_USER=... SMTP_PASSWORD=... python digest.py   # full run with email
```
