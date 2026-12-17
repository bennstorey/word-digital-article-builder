# Known issues

Open problems with evidence, so they can be picked up without re-deriving them.

---

## 1. Web images downloaded but not placed (layout has too few slots)

**Reported:** 2026-08-28
**Article:** https://www.topgear.com/car-news/hot-hatch/these-are-12-best-hot-hatches-all-time
**Status:** FIXED 2026-09-25 — Type 4 "snippet list" (see the note under NEXT SESSION below)

Images were fetched and added to the dossier correctly; they were not placed into
the article.

Measured on that URL:

| Article type chosen | contentType | Entries | Images found | Image slots | Placed |
|---------------------|-------------|---------|--------------|-------------|--------|
| Type 3 — Crosshead  | listicle    | 12      | 13           | **2**       | 2      |
| Type 1 — Countdown  | listicle    | 12      | 13           | **13**      | 13     |

Cause: the crosshead template has one `image` component plus one `header-image`.
The numbered templates have one `image` per entry (50). A listicle converted as
Type 3 therefore has nowhere to put all but two of its pictures.

Workaround: convert listicles as Type 1 or Type 2.

Proper fix (not done): when `content.contentType === 'listicle'`, select a numbered
layout automatically instead of leaving it to the dropdown — the parse already
knows it is a listicle (`debug.listicle`). Alternatively let `buildCrosshead`
append an image component per entry.

### NEXT SESSION — likely needs a fourth template (decided 2026-09-18, not started)

> **Done 2026-09-25: Type 4 — Snippet list.** It is the ascending template with each title's number and space removed (Benn: name alone, in the title's normal style), keeping document order.
> - **Auto-selected:** from topgear.com's `numberedList: false`, and for Word docs whose bold item names match a count in the headline.
> - **Results:** both articles above now give 12 entries with 13 frames for 13 images, where only 2 were placed before. "50 silliest American cars" gives 50 items and 51 frames.
> - **Placement:** pictures are placed by item position, or by filename number such as "7 - x.jpg".
>
> Earlier note: **2026-09-25:** article-type **auto-detect** now exists (`detectArticleType` / `detectTypeFromNumbers` in `index.html`). The snippet-list template should hook in there. Unnumbered bold-heading lists are detected as crosshead today. Word test doc: "50 of the silliest… American cars" in the TG AN+ WhatsApp export (50 bold headings, no numbers).

Reproduced again on the V12 engines article
(https://www.topgear.com/car-news/supercars/12-greatest-and-strangest-v12-engines-ever-made):
converted as Type 3, all 13 images uploaded but only 2 were placed (hero ->
`header-image`, entry 1 -> the single `image`), 11 left loose in the dossier.

These articles are **snippet-style entries**: a list of named items, each with a
picture and a paragraph, but **no numbers**. Neither existing layout fits:
Type 1/2 would add numbers that aren't in the source, and Type 3 has no image
slot per entry.

TopGear already flags the difference in `__NEXT_DATA__` —
`props.pageProps.content.numberedList`:

| Article | contentType | numberedList | items |
|---------|-------------|--------------|-------|
| 30 most tasteless cars | listicle | **true** | 30 |
| 12 best hot hatches | listicle | **false** | 12 |
| 12 greatest V12 engines | listicle | **false** | 12 |

So the plan to pick up:

1. A **fourth template, "snippet list"**: per entry an image, the item title
   (no number), then body — i.e. the numbered group without the coloured
   number op. Needs a `.digitmpl` built in Studio, or derived from the
   countdown template by stripping the number from the title component.
2. **Auto-select from the source**: listicle + `numberedList: true` -> Type 1/2
   (use `reversedList` for countdown vs ascending); listicle +
   `numberedList: false` -> snippet list; anything else -> crosshead. Keep the
   dropdown as an override, and say in the UI why it was chosen.
3. Decide whether .docx input can hit this case too (bold names, no numbers —
   today's auto-numbering fallback in `parseNumbered` would wrongly number it).

---

## 2. Follow / Newsletter furniture images do not resolve

**Reported:** 2026-08-28
**Status:** FIXED in build `7c8ac957`

### What was going on

The `apple-news-follow` components in our templates carried hard-coded object IDs,
a different set in each template:

| Template  | Follow image / dark | Newsletter image / dark |
|-----------|---------------------|-------------------------|
| crosshead | 72512 / 72509       | 72510 / 72511           |
| countdown | 72516 / 72513       | 72514 / 72515           |
| ascending | 72519 / 72518       | 72517 / 72520           |

Of those 13 IDs, `GetObjects` returns only **four**:

| IDs | Exists | Note |
|-----|--------|------|
| 72514, 72515, 72517, 72520 | yes | newsletter pairs belonging to old articles |
| 72509, 72510, 72511, 72512 | **no** | crosshead's set — gone |
| 72513, 72516, 72518, 72519 | **no** | gone |
| 48816 | **no** | gone |

So the template IDs pointed at objects that mostly no longer exist, and nothing in
the create flow linked any furniture into the dossier — which is exactly why the
images were "not linked or present in the dossier".

A search for `Name contains "tg-follow"` returns 983 objects
(`tg-follow-newsletter-signup-{light,dark}-wide-<N>`). Those are per-issue
variants, which initially suggested the furniture was copied per article. It is
not — see the fix below.

### Superseded reading

An earlier note here guessed that only the countdown/ascending IDs were wrong and
crosshead's were good, because a known-good exported article used `72512/72509`
and `72510/72511` and its bundle contained those PNGs. Studio says those four no
longer exist — that article referenced furniture deleted since. **Do not "fix"
this by copying crosshead's IDs onto the other templates.**

### The fix

The furniture is **not** copied per article: `GetObjects` on the shared assets shows the *same object ID* related to
both the `general-furniture` dossier (52254) and to each article's dossier. Studio
makes an asset appear in an article by adding a `Contained` relation to the
existing object, not by duplicating it.

The canonical assets, all in Brand `Top Gear` / Category `Edit`, targeted at
Apple News / "Shared Assets":

| ID | Name | Use |
|----|------|-----|
| 91357 | `tg-logo-tech-blue4x-88` | Follow, light |
| 91358 | `tg-logo-white4x-100` | Follow, dark |
| 91356 | `tg-follow-newsletter-signup-light-wide-88` | Newsletter, light |
| 91355 | `tg-follow-newsletter-signup-dark-wide-88` | Newsletter, dark |

So the fix is two parts:

1. All three templates now reference those IDs (previously each template carried
   its own stale set). The 983 `tg-follow-newsletter-signup-*-wide-<N>` objects
   are per-issue variants, not something to create per article.
   This includes the **footer block** — the `container` component with
   `styles.style = "_option14"` ("14: AN Footer"), whose image is nested inside
   `containers.main` and referenced the long-deleted `48816`. It now uses
   `91358` (`tg-logo-white4x-100`), the same asset as the Follow dark variant.
   Note `applyImageIds()` only fills top-level `image`/`header-image`
   components, so article pictures can never leak into the footer container.
2. `linkFurnitureToDossier()` adds a `Contained` relation from the new article's
   dossier to each of the four objects during create, so they are present in the
   dossier. It runs before the article is built and never fails the run.

Note the "Follow this channel" image is the Top Gear **logo** (`tg-logo-*`), which
is why searching for `follow-channel` found nothing.

---

## 3. Images appear unplaced if the article is opened immediately (FIXED)

**Reported:** 2026-08-28
**Status:** fixed in build `0dc7a5a6`

Images placed correctly, but only if the article was not opened too soon after
creation.

Cause: `CreateObjects` returns an object ID as soon as the record exists, but
Studio generates renditions asynchronously afterwards. The article was being built
and created immediately, so opening it before ingest finished showed empty
placements.

Fix: `waitForImagesReady()` polls `GetObjects` with `Rendition: 'thumb'` after
upload and waits until every new image reports a file, before the article is
built. It shows "Waiting for Studio to process images (n of m)…", times out after
60s rather than blocking forever, and a failed poll never prevents article
creation. Anything still pending is named in the completion notification.

---

## 4. Some article images silently fail to create in Studio (FIXED)

**Reported:** 2026-09-18
**Article:** https://www.topgear.com/car-news/supercars/12-greatest-and-strangest-v12-engines-ever-made
**Status:** fixed in build `82a517d9`

Only 3 of 13 images reached the dossier (`v12`, `Untitled-1_46`,
`Untitled-2_24`). All 13 fetched fine, directly and through the proxy.

Cause: 10 of the 13 stored filenames carry a Drupal path parameter, e.g.
`_V2A0009V2.jpg;jsessionid=null_1.jpg`. `imageNameFromUrl()` only stripped the
final extension, so the object name became `_V2A0009V2.jpg;jsessionid=null_1`,
which `CreateObjects` rejects (S1026, invalid characters). Exactly the three
images without the parameter succeeded.

Fix: the image name is cut at the first `;`, giving `_V2A0009V2` — the same name
Studio already holds for earlier copies of that photo. If Studio still rejects a
name, one retry uses a strict `[A-Za-z0-9 _-]` form, falling back to
`topgear-image-<n>`. The standalone ZIP download was never affected: it names
files positionally.

## 5. Word-numbered list articles parsed to almost nothing (FIXED)

**Reported:** 2026-09-25 (found while testing auto-detect on the 13 Word docs in the TG AN+ WhatsApp export)
**Docs:** "51 Worst Cars AN+", "Ugliest F1 cars"
**Status:** fixed in build `7fd0f596`

The entries were numbered with Word's automatic numbering. mammoth drops the
numbers and emits each entry heading as its own one-item `<ol><li>` (the body
copy between them breaks the list), so the `N. Name` rule never matched.
"51 Worst Cars" parsed to 2 entries and "Ugliest F1 cars" to 0. The docx
numbering (`word/numbering.xml`) showed a single decimal list starting at 1,
so the documents read 1 → N.

Fix: `wordListEntries()` treats an `<ol>` item followed by ordinary paragraphs
as an entry heading, numbered by position. It needs three or more, so a short
numbered list inside the copy is left alone. The name is taken whole, so
"1972 Eifelland" keeps its year. Result: 51 and 15 entries. Auto-detect reports
these as "Word numbered list, 1 → N" (ascending).

## 6. Comment author inside Studio not verified (OPEN)

**Reported:** 2026-09-25
**Status:** open, low risk

Comments added by the plug-in carry `userId` from
`ContentStationSdk.getInfo().CurrentUser.UserID` (falling back to `User`,
`ShortName`, then empty). The shape of `getInfo()` inside Studio hasn't been
inspected. Comments written with `userId: "benn.storey"` render correctly
(lab object 93514). If a plug-in-created comment shows no author, log
`ContentStationSdk.getInfo()` in Studio's console and adjust `currentUserId()`
in `plugin-shell.js`.

## 7. Sectioned list built as a crosshead article, no picture frames (FIXED)

**Reported:** 2026-10-05 (Benn, "The 40 Best Used EV Bargains!", created from WhatsApp as article 94889)
**Status:** fixed in the build after `51a2d2be`

The doc is 40 unnumbered bold car names grouped under 8 Word headings for the
price bands ("Up to £5,000"…). The detector counted headings and bold names
together (48), which didn't match the "40" in the headline, so it fell back to
Type 3. A crosshead article has no per-item picture frames, so none of the 40
pictures (fetched, and named `1 - …` to `40 - …`) were placed.

Fix: `parseCrosshead` marks entries that came from Word headings. When a doc
mixes headings and bold names, the headings are sections (`isSectionHeading`)
and only the bold names are items. Type 4 carries sections as
`{ section: true }`, and `buildNumbered` emits them as the crosshead template's
alternate-style `crosshead` component, with no picture frame, between the
groups. Result on the real doc: 40 items, 8 sections, 41 frames, 41 of 41
filled from the real filenames. The 13 earlier test docs detect as before.

## 8. Article refused for its name; "Nothing was created" was untrue (FIXED)

**Reported:** 2026-10-06 (Benn; headline beginning "These are the UK's top…")
**Status:** fixed in the build after `ab79c4fc`

`CreateObjects` failed with S1026 ("Name has invalid characters or is too
long") at all three name lengths, down to 25 characters, so the cause was a
character, not the length. The name sanitiser only removed the documented
`/ \ : * ? " < > |`; the headline had an apostrophe. (Which character exactly
was not confirmed on the lab: the Studio connector was failing lookups that day.)

Fix 1: `webSafeName()` is an allow-list of letters, digits, spaces, `-`, `_`
and `.`. Accents are folded, apostrophes and quote marks dropped, dashes become
`-`, `&` becomes "and", thousands commas go, everything else becomes a space.
An empty result becomes "Untitled article". Only the object name changes.

Fix 2: pictures are created before the article, so when the article failed the
dialog's "Nothing was created" was false, and a retry would have uploaded a
second set. The dialog now says how many images are already in the Dossier and
reuses them on the next Create.

## 9. URL source: "HTTP 400 … make sure server.js is running" (FIXED)

**Reported:** 2026-10-07 (Benn, a Jaguar Type 01 article, in Studio)
**Status:** fixed in the build after `2dc8a12a`

The proxy answers 400 when the address has no scheme ("www.topgear.com/…",
"Malformed url param") or is `http://` ("Only https:// targets are allowed").
The plug-in passed the pasted text through untouched, and its error text was
left over from the standalone tool ("make sure server.js is running… open
http://localhost:3456"), which means nothing inside Studio. The URL box was
also only a few characters wide (`input[type=url]` had no width rule), so the
missing `https://` could not be seen.

Fix: `normaliseArticleUrl()` trims the paste, adds or corrects `https://`,
maps `topgear.com` / `m.` / `amp.` to `www.topgear.com`, drops the query and
fragment, and refuses other sites with a plain reason. The cleaned address is
written back into the box. Errors now say what happened (the proxy's reason, a
404 from topgear.com, a timeout, or the proxy being unreachable); the
localhost hint only appears when running locally. The box is full width.


## 10. Big read from a URL: pull quote twice, galleries missing, spec lines run together (FIXED)

**Reported:** 2026-10-07 (Benn, the Jaguar Type 01 big read, `longForm`)
**Status:** fixed in the build after `b3c9b136`

Three separate causes in the web path:

- **Pull quote twice.** The page marks a pull quote as
  `<blockquote><p>…</p></blockquote>`. `paras()` matched both the blockquote
  and the paragraph inside it. It now returns innermost blocks only (a list
  item wrapping a paragraph was doubled the same way). A pull quote is kept
  once, in place, as plain body text, and gets a comment ("Pull quote on the
  web page… style it or delete it"). Top Gear's component set has no quote
  component, so there is nothing to style it with automatically.
- **Galleries missing (4 of 29 pictures).** Galleries are not in the article
  fields; they are JSON inside the body:
  `<script type="application/json">{"component":"Carousel"|"InlineGallery","props":{"media":[{"image":{"src"}}]}}`.
  `extractArticleImages()` now reads those in reading order, plus
  `headerImage` and `footerImage`. Inline body pictures are fetched at full
  size (the `/styles/<style>/public/` part removed). The opener repeated as
  `headerImage` or as the first carousel slide is taken once.
- **Spec lines run together.** The closing paragraph is
  `<strong>Price</strong>: …<br><strong>Powertrain</strong>: …`. The bold
  "Price" was read as a crosshead — the only one — so the whole article became
  its intro and the rest of the paragraph its body, with the `<br>`s dropped.
  A bold label followed by a colon, or several bold labels on `<br>` lines, is
  now body text; `<br>` becomes a line break (this also keeps Word soft
  returns, which were dropped before).

Side effect, intended: a web article with no crossheads at all is now built
the way the Word path builds one — first paragraph in the styled opening, the
Follow block after it — instead of an empty section title followed by plain
body.

**Slideshows (added the same day).** A gallery inside the body of a web
article is now built as Top Gear's `slideshow` component, where it sat in the
copy. `paras()` swaps each gallery block for a marker, the parsers carry it as
a `{ gallery: [urls] }` body part, `buildCrosshead()` emits the component
(shape copied from a published TG article), and `placeGalleries()` swaps each
slide's web address for the Studio Image id once the pictures exist. A slide
whose picture failed is left out; a slideshow with none is removed; with
"add images" off, or in the standalone download, no slideshow is emitted.
The Jaguar page gives two: 14 and 11 slides.

**Still open:**
- Not yet seen in Studio: that the server accepts a slideshow built this way.
- Only the crosshead layout builds slideshows. In a list layout the gallery
  pictures go to the item frames and the Dossier.
- Only galleries inside the body. A news article's top carousel (the
  `carousel` field) and single inline pictures still go to the Dossier unplaced.
- The closing frame takes the first gallery picture, which is then also a slide.
- `carReview` pages still come through with no body text.

## 11. Numbered list: section headings not styled; a numbered picture moved by the AI (FIXED)

**Reported:** 2026-10-08 (Benn, a 62-item numbered list from WhatsApp)
**Status:** fixed in the build after `e41b519f`

- **Section headings.** The doc had two Word headings among the numbered
  entries (one above entry 1, one above entry 11). §7 handled headings only in
  unnumbered lists; in a numbered list the first became a lead paragraph and
  the second the last body paragraph of entry 10. `parseNumbered()` now carries
  a Word heading on the entry that follows it (`entry.sectionBefore`), and
  `buildNumbered()` emits it as the `crosshead` component where the displayed
  order enters that section, so a countdown still has each heading above its
  own group. The preview list shows them as "(section heading)".
- **Picture on the wrong entry.** The file was named `10 - <car>.jpg`; entry
  10 is a general item with no car of its own, and the same car is entry 51.
  The AI matched by what it saw and `entryOfImage()` took the AI's answer
  before the file name, so frame 10 stayed empty. The number on the file name
  now comes first; the AI's reading is used only when the name has no number.
  When the two disagree the entry gets a comment saying so. The receiver does
  the same check (`keepFileNumbers`) and tells the model to keep the number.

## 12. Crosshead article from WhatsApp: only the opener and closing picture placed (BUILT, AI step not yet run live)

**Reported:** 2026-10-10 (Benn, a first drive with 13 pictures and 9 crossheads)
**Status:** built in the build after `51a58c24`; the AI's section matching has
not run on a real article yet

The crosshead layout has two frames, so 11 of 13 pictures went to the Dossier
unplaced. Benn's brief: pictures placed individually where they relate to the
text, and as galleries where there are more than are needed.

Layout rules, measured on seven published Top Gear crosshead articles
(component order of each): a picture or gallery sits at the end of a section,
before the next crosshead; not every section has one; galleries hold 3–10
pictures; the closing picture stays with the score.

- **Receiver:** `inspectDocx` lists the article's crossheads; the picture step
  sends the copy and asks, per picture, which section it illustrates and how
  surely (`selection.placements`). Headings and file names the AI invents are
  dropped.
- **Plug-in** (`sectionPictures`): the first two pictures in upload order are
  the opener and the closing picture. Each section takes the one picture
  matched to it most surely, at 0.7 or above, placed at the end of the section.
  Everything else goes in one gallery at the end of the last section (two or
  more; a single leftover stays in the Dossier). Each placement gets a comment
  with the AI's reason.
- **Engine:** a `{ picture: url }` body part, held as a placeholder component
  until the pictures exist so the fixed frames are counted without it.

**File-name numbers (Benn, 2026-10-12):** on listicles the numbers are the
entry order and decide placement (§11). On first drives and similar they are
export numbers and mean nothing; the AI is told to ignore them.

**Changed 2026-10-12 (Benn, after the first real article):** the first build
put one matched picture, the gallery and the closing picture in a run at the
bottom. Benn's layout instead: a picture frame above every crosshead from the
second one down (the first sits just under the opener). A frame is filled when
the AI's match for the section below it is 0.5 or better — its sound matches
came in at 0.5–0.6, so the 0.7 used for chat links placed almost nothing — and
is otherwise left empty with the usual comment. Empty frames must be deleted
before publishing. No gallery is built automatically; unplaced pictures stay in
the Dossier and the editor adds a gallery where it belongs.

## 13. Comments too long to read (FIXED)

**Reported:** 2026-10-12 (Benn)
**Status:** fixed in the build after `1a58a443`; the AI-side brevity needs the receiver deployed

Benn's rule for every comment the tool writes: the problem and the suggested
fix, or one short fact; a justification in a few words; never a paragraph.

- Every fixed text is rewritten short ("Empty frame: fill or delete.").
- AI answers pass through `brief()`: first sentence, cut at a word (80–160
  characters depending on the note).
- Notes that land on the same words become one bulleted comment.
- Notes about things the tool already handles (feed headline, the "Web
  gallery" / "PICS:" line) are dropped.
- Prefixes shortened: "AI: " for the AI's notes, none for the tool's.
- Receiver: the AI is asked for 10–20 words per answer, problem then fix.

## 14. Dialog rework: stages, visible progress, content reuse styling (BUILT, not yet seen in Studio)

**Asked for:** 2026-10-12 (Benn)
**Status:** built in the build after `15d071a5`; checked in a local harness, not in Studio

- **Three stages**, one on screen at a time, with a numbered stepper:
  *Source* (where the article comes from, layout) → *Check* (headline fields,
  pictures and comments options, entries folded away) → *Create*.
- **Progress lists** (`stageList()`): one row per step with a spinning mark, a
  running clock, a bar where there is a count, and the time each step took.
  Loading shows fetch / AI checks / read / layout; creating shows pictures
  added (n of N), Studio processing them (n of N), and the article. A failed
  step turns red with the reason and a Back button. Before, the only sign of
  life was the button's label.
- **Styling** from the content reuse plug-in (`15-styles.js`): slate, amber
  and teal tokens, its stepper, fields, amber action button and stage list.
- **Article info box** cut to one status line, a few one-line bullets, and the
  AI's notes folded under "AI notes (n)". Status line texts shortened. The
  receiver key is folded away once stored.
- Buttons are pinned to the bottom of the dialog.

Element ids are unchanged, so the logic underneath is the same as before.

## 15. URL list: pictures one frame out from the hero's own item onwards (FIXED)

**Reported:** 2026-10-20 (Benn, "longest-range electric cars", a 37-item countdown)
**Status:** fixed in the build after `c83ba600`

The page's main picture was also item 3's picture. The file is downloaded once,
and the URL source placed pictures by position, so from item 3 on every frame
took the next item's picture and item 1 was left empty (version 0.1 of the
article). `parseFromUrl()` now returns `imageEntries` (downloaded address →
entry number, matched by file name when the hero and the item spell the
address differently), and the plug-in places URL list pictures by entry with
the page's main picture as the opener, the same way it places WhatsApp lists.
A shared picture is placed in both frames. Local check: 38 of 38 frames
filled correctly.

## 16. Article templates read from Studio, not only from the plug-in (BUILT, not yet seen in Studio)

**Asked:** 2026-10-27 (Benn: "start with using templates from the system for the templates that we have")
**Status:** built and checked locally; needs a run in Studio

When an article is created, the plug-in now reads its article template from
Studio by ID (`BRAND_DEFAULTS['3'].templates`), under the editor's own session:

| Type | Studio template | ID |
|---|---|---|
| countdown | Ad hoc Apple-features-long numbered list 50-1 | 66075 |
| ascending, snippet | Ad hoc Apple-features-long numbered list 1-50 | 67380 |
| crosshead | Ad hoc Apple-features-generic-crossheads | 66074 |

All are in dossier "2024-tg-templates" (29570). The created article takes the
template's component set, Look and Feel and Twixl collection, so an edit to a
template in Studio reaches the next article.

- **Not linked to the template ID (2026-10-28):** build 282729bf also sent
  `C_CS_ARTICLE_TEMPLATE_ID` and `C_ARTICLE_TEMPLATE_NAME` on create. Studio
  then stores the template's own file instead of the uploaded one: article 97765
  came out byte-identical to 66074 (template furniture 72509–72512, no copy, no
  pictures placed). Both properties are no longer sent.

- **Furniture:** the Follow and Newsletter blocks and the "Discover more" logo
  are pointed at the shared pictures (91355 to 91358) by `useSharedFurniture()`,
  as §2 established. Checked 2026-10-27: after that swap the three Studio
  templates are identical to the built-in copies, so articles come out as before.
- **Fallback:** if Studio can't be read, or the file isn't a usable template,
  the built-in copy in `TEMPLATES` is used and the run's step list says so in
  red ("Read the article template from Studio").
- **Not yet:** the Check stage's frame count still uses the built-in copy; the
  long-term review template (71375) has no builder yet; the web version has no
  Studio access and keeps the built-in copies.

## 18. Word doc built without its pictures: the receiver refused a stale key and the plug-in carried on (FIXED, not yet run in Studio)

**Reported:** 2026-11-19 (Benn, article 99343 "180 new cars on the way between
now and 2028", dossier 96377, an update of 96705)
**Status:** built in `plugin-shell.js`; dev build only — nothing promoted or
deployed; needs a run on lab-studio with the right key and once with a wrong one

- **What happened.** "Fetch the linked pictures and run the AI checks" was
  ticked. The doc linked a Dropbox folder of 13 pictures in its first line
  ("New pics: https://www.dropbox.com/scl/fo/…", bare text, no hyperlink —
  `docx-links.js` reads bare URLs, so that was fine). The article came out
  with 181 empty image frames and only the two logos related.
- **Cause.** The browser's stored receiver key (`wdab-receiver-key`, 10
  characters) was not the receiver's `RECEIVER_KEY` (32). The receiver
  answered 401 to `POST /docs`; it kept no trace (no bundle, no file). The
  plug-in's Word path caught every receiver failure, wrote one line into
  `docx-info` ("Pictures were not fetched. … converted without them") and
  built the article anyway. The box is auto-ticked whenever *any* key is
  stored, so the dialog looked ready. Posting the same doc with the right key
  (`curl`, as the plug-in does) fetched all 13 pictures in 83 s and the AI
  matched them to entries 159, 172, 176…
- **Fix.** `receiverFetch` marks a 401 with `status`. When the dialog opens
  (and when a key is typed), `checkReceiverKey` tries the stored key with
  `GET /bundles?all=1`: a refusal unticks the box, opens the key field and
  says so in `docx-key-note`; an unreachable receiver is left alone. On the
  Word path a receiver failure now rejects the pipeline with
  `err.pictures = true`: the import stops, the error reads "Pictures were not
  fetched: … Fix the receiver key and read the document again, or untick …
  to build the article without pictures". Going on without pictures is the
  editor's choice.
- **Not fixed here.** The tool still never reuses the pictures already in the
  Dossier from the earlier article (§17's "Update of an earlier article" does,
  in the dev build). 99343 itself still needs its 168 old pictures carried
  over by car name and the 13 new ones placed.

## 17. Numbered pictures placed by number alone: 40 pictures on the wrong entries (FIXED, not yet run in Studio)

**Reported:** 2026-11-18 (Benn, article 99305 "The 115 most tasteless cars of
all time", an update of 88319 "The 74 most tasteless cars", dossier 77409)
**Status:** built; receiver tests pass; needs a run on lab-studio with 99305's
Word doc and pictures (dev build only — nothing promoted or deployed)

- **What happened.** The writer numbered the 40 new pictures 1 to 42 as a
  running number for the 41 new entries (75 to 115): `1 - Mercedes-AMG GT
  SUV.jpg`, `2 - Audi SQ9.jpg`… Since §11 the number on the file name came
  first, so the Mercedes-AMG GT SUV went on entry 1 (BMW X6) and so on down the
  list. Every file name carried the car's name, which matched the entry title.
  Benn fixed 99305 by hand (name matching placed 37 of 40; the 67 old entries
  got their pictures from 88319 by title).
- **The rule now** (`decideEntries`, in the engine and in the receiver's
  `entries.js`, with tests on the real 99305 names in
  `receiver/test/entries.test.js`): the words of the file name decide. They are
  compared with every entry title, weighted so a make shared by several entries
  counts for less than a model name in one; a title is taken when the shared
  words cover 0.6 of either side and include something more than the make
  ("Aston Martin V12 Speedster" does not match "Aston Martin Cygnet"). The
  number is a stand-in for a name with no words, and a tiebreak when the same
  title appears twice (Cadillac Escalade ESV at 5 and 91). The numbers are
  trusted as entry numbers only when the numbered names mostly agree with them
  — then a lone disagreement keeps the desk's number (§11's `10 - Renault
  4.jpg`, chosen for entry 10) and the entry gets a comment. On 99305 they all
  disagree, so the names win everywhere and a name that matches nothing stays
  in the Dossier, listed in a comment on the headline, with the usual "fill or
  delete" comment on its empty frame. The AI's reading of the picture comes
  last, as before. On 99305's names this places 35 of 40: unplaced are the
  three Benn could not place (McLaren M-81, Lotus 3 Eleven, Aston Martin V12
  Speedster) and two whose names name another car than the entry (Rolls-Royce
  Corniche for Silver Shadow, Mercury Lynx for Mercury Bobcat), which Benn
  placed by eye.
- **Update of an earlier article.** Stage 1 now lists the Dossier's digital
  articles ("Update of an earlier article"). The plug-in reads the chosen
  article's JSON (same Studio call as the templates), maps each entry title to
  the picture above it (`previousPictures`), and fills every frame the new
  pictures left empty (`fillFromPrevious`), the header included when the new
  article has no opener. New pictures win; a repeated title takes the earlier
  picture at its first occurrence and the new one at the second. The earlier
  pictures are in the same Dossier already, so the article references their
  ids like the new ones and Studio makes the Placed relations. A comment on
  the headline says how many were reused.
- **Receiver.** `ai.js` `settleEntries` replaces `keepFileNumbers`: `entry` is
  the decision, `aiEntry` the model's own reading, plus `placedBy` and
  `conflict`. The opener exclusions in `pipeline.js` use the same decisions. The
  model is no longer told to keep the file number.
- **Not yet:** the Check stage's "n of its pictures match" count uses the
  built-in template; the standalone web page has no Studio access, so it
  has no update option.

## 19. "Every …" list built as a crosshead article: opener and closing picture from the upload order, first car with no picture (FIXED, not yet run in Studio)

**Reported:** 2026-11-30 (Benn, article 100266 "Every old-school off-roader on
sale right now", dossier 100231: 33 cars as bold names, pictures named `1 -
Chevrolet Colorado ZR2.webp` … `33 - Scout Terra.webp`)
**Status:** built in plug-in and receiver; receiver tests pass (56); the
crosshead path checked in node on a 100266-shaped article; nothing published
or deployed

- **What happened.** The headline carries no count, so the doc was read as a
  crosshead article (Type 3), and §12's first-drive rules ran: the first two
  uploads (`3 - Ford Bronco`, `15 - Land Rover Defender`) went to the header
  and the closing frame, the first crosshead (Colorado) got no frame, and the
  Bronco's and Defender's own sections stayed empty. Benn fixed it by hand
  (v0.29) and ruled: the opener may be duplicated with its entry; every entry
  gets its picture; nothing goes in a frame at the end.
- **Detection** (`looksLikeSnippetList` in the engine, the same rule in the
  receiver's `docx-links.js`): five or more bold items under a headline that
  starts "Every …" or "All the …" are a snippet list (Type 4), count or no
  count. Question-style crossheads still mean an article. 100266's doc now
  builds as a list: a frame per car, placed by file name, the opener the AI's
  pick (placed twice when it is an entry's picture, never the first entry's).
- **Crosshead path by name** (`sectionPictures`, for a crosshead article whose
  pictures are nevertheless named for its sections): when half or more of the
  pictures name a crosshead by the words of their file name (`matchEntry`),
  every item gets a frame above it, the first included (a lead picture before
  the first crosshead); section headings (Word headings) get none; frames fill
  by name first and by the AI's section matches second; the opener is the AI's
  pick unless it is the first item's picture; nothing is taken from the upload
  order; the closing frame is dropped (`meta.closingPicture === false` in
  `buildCrosshead`). The "Frames: n of m filled" comment says how many were
  placed by file name. Otherwise §12's rules are unchanged.
- **Comments name the file** (Benn, 2026-11-30): "AI: picture above chosen for
  this section: 6 - Ford F-150 Tremor.jpg — rock-crawling, matching the rock
  mode", so a numbered, named file can be checked against its frame without
  taking the AI's word.
- **Watermarks** (Benn, 2026-11-30, a Getty preview with its credit printed
  across a Williams FW28 in another article): the receiver's picture step now
  also returns `selection.watermarked` — every picture carrying a stock-agency
  watermark, a credit or logo printed over it, or a preview stamp or ID
  (`ai.js` `selectImages`; badges and sponsor logos on the car are not
  watermarks). The plug-in (`watermarkNotes`) comments every frame holding
  one: "Watermarked (Getty Images, credit …): file. Replace before
  publishing", and the headline when the picture was not placed. Judged from
  the same thumbnails the opener is chosen from, so a faint stamp can be
  missed; a clear overlay like Getty's is what it is for.
- **To ship:** commit both repos; `publish-plugin.sh dev`, prove on Discovery,
  `publish-plugin.sh promote` for the lab; `fly deploy --remote-only --ha=false`
  for the receiver.

## 20. URL list: untitled "coming soon" items numbered on, their section heading and car names as copy; read-more links indented (FIXED, not yet published)

**Reported:** 2026-12-01 (Benn, article 100426 "The 13 best electric hot
hatches you can buy right now", from
https://www.topgear.com/car-news/hot-hatch/best-electric-hot-hatches)
**Status:** fixed in `index.html` and `plugin-shell.js`; checked in headless
Chrome against the saved page data: the build now matches Benn's hand-fixed
v0.27 component for component, and the extras' pictures land in their frames
for both list directions. Not committed or published.

- **What topgear.com sends.** The three items after the list have
  `title: null`; the car name is an `<h3>` at the top of the item body, and
  the first of them carries the section heading `<h2>What else is coming
  soon?</h2>` above it. `parseListicleItems` read only `item.title`, so the
  extras came out as entries "14 ", "15 ", "16 " with an empty name, the
  section heading as their first paragraph and the car name as plain copy;
  the Leapmotor's picture sat above the "14" title, so the section heading
  ended up under the picture.
- **Parser** (`parseListicleItems`): headings above an item's copy are read
  first. An untitled item takes the last of them as its name and is marked
  `unnumbered`; any heading left above that opens a section
  (`entry.sectionBefore`, the same field the Word path uses). Only titled
  items count for the numbering; extras are numbered on after the list
  (`titled + 1 …`) so their pictures can still be matched.
- **Builder** (`buildNumbered`): extras keep the document's order after every
  numbered entry, in both directions, and their title is the name alone (as a
  Type 4 item). A section heading inside a numbered list is now set as the
  desk does it by hand (`pushSectionHeading`): the previous entry's separator
  in variant 4, then the heading as a centred `title` — 100426 today, and the
  pickup trucks' "RANGE EXTENDERS" (93132). Until now it was a plain
  `crosshead`; this also changes Word-doc lists with headings (§11).
- **Read-more links** (`bodyStyles`): a body paragraph that is only a
  hyperlink ("Read the full review here") is set in body variant 1, without
  the first-line indent, on every path (numbered, crosshead, lead copy).
- **Frames** (`assignSlots` in the shell): a frame whose title has no number,
  in a list that has numbers, is numbered on in frame order, so the extras'
  pictures place by entry like the rest.
- **To ship:** commit; `publish-plugin.sh dev`, prove on Discovery,
  `publish-plugin.sh promote` for the lab.

## 21. Articles linked from topgear.com in the chat were never offered (BUILT 2026-12-01)

**Reported:** 2026-12-01 (Benn: the 17:31 export said "no new articles"
although Jack had posted "Can we upload this please Benn? Thanks
https://www.topgear.com/car-news/hot-hatch/best-electric-hot-hatches")
**Status:** built in the receiver and the plug-in; receiver tests pass (63);
the three links of the last fortnight resolve on the live pages.

- **What happened.** The receiver only ever made a bundle from a Word doc. A
  topgear.com link was classified (`topgear`) and ignored, so a request made
  with a link had to be built by pasting the URL into the plug-in by hand. In
  the chat's history 143 of 160 topgear.com links were Jack's requests.
- **Receiver.** A topgear.com article link from a writer (not an editor in
  `EDITOR_SENDERS`; not in a message that also carries a doc or a picture
  link) is a bundle of `kind: 'url'` (`bundle.js` `findAnchors`,
  `classify-link.js` `topgearArticle`). No doc, no Dropbox, no AI: the
  receiver reads the page once for its headline and shape (`web.js`,
  `pipeline.js` `describeWeb`) and lists it with `pictureStatus: 'web'`. An
  editor's apple.news reply marks it built by hand like a doc.
- **Plug-in.** A `url` bundle in *From WhatsApp* loads through the URL
  source's path (`readWebArticle`: `parseFromUrl`, pictures by item), then is
  marked imported in the shared inbox like a doc bundle. The summary shows
  the page link; the article gets one comment naming the page and who asked.
  Pictures come from the page, so the bundle picture logic
  (`sectionPictures`, `bundlePlacement`) is skipped for it.
- **Not done.** Writers' links that are references, not requests (Ollie's
  "Zeekr: <link>"), will be listed too; the editor ignores them. A link
  posted by an editor is never an article.

## 22. Numbered list: a trusted file number beat the car name, 19 pictures one entry off (FIXED 2026-12-07)

**Reported:** 2026-12-07 (Benn, article 100658 "The 75 ugliest cars of all
time", dossier 100582)
**Status:** fixed in `decideEntries` (index.html and the receiver's
`entries.js`, kept in step); receiver tests pass, with the article as a fixture
(`receiver/test/fixtures/ugliest-100658.json`).

- **What happened.** The Word doc had 75 entries; the 76 pictures kept the
  numbering of an earlier 76-entry draft (1–76, no 55: entry 55 was cut). 54
  names agreed with their numbers, so the numbers were trusted, and the rule
  then let a trusted number beat a name that matched one entry. Result: 27 and
  28 swapped (Subaru Impreza Casa Blanca, Chevrolet HHR), frame 55 (Mini
  Countryman) empty, 56–71 each showing the previous car, "72 - Mitsubishi
  Colt CZC" left loose in the dossier. Benn fixed the pictures by hand.
- **Rule now.** A name that matches one entry places the picture there; the
  number is a tie-break (the same title twice), a stand-in (a bare "29.jpg" or
  a name with no words in common with any title, only when the numbers are
  trusted), and it still wins when the name also mentions the numbered entry
  by a distinctive word ("32 - Mansory BMW XM" where 32 is "Anything modified
  by Mansory" and 33 is "BMW XM"). Every placement whose number disagrees
  keeps its "Check the picture" comment. This reverses the §11 decision for
  "10 - Renault 4.jpg": it now goes to the Renault 4 entry, flagged, not to
  entry 10.

## 23. URL list whose titles open with a year: no picture placed, intro built as an empty item (FIXED 2026-12-08)

**Reported:** 2026-12-08 (Benn, article 100764 "The 15 ugliest Formula One
cars ever made", dossier 100747, built from the topgear.com page)
**Status:** fixed in `assignSlots` (plugin-shell.js) and `parseListicleItems` /
`parseFromUrl` (index.html); published to Discovery and promoted to the lab
2026-12-08 (build ddc868f1), proven on the page's JSON, not yet on a rebuild
of 100764 in Studio.

- **What happened.** All 16 pictures were fetched, named from the page
  ("1. Eifelland" … "15. 2024 anything") and added to the Dossier, and the
  page said which item each belongs to. `assignSlots` reads the entry number
  from the first digits of each frame's title; these titles open with the
  car's year ("1972 Eifelland", "1979 Ensign N179"), so the frames were
  numbered 1972, 1979, 1973… No picture's entry matched a frame, so only the
  opener went into the header and the 15 entry frames were left empty with an
  "Empty frame: fill or delete." comment each. Benn placed them by hand
  (versions 0.2–0.17).
- **Second cause, hidden behind the first.** topgear.com carries the intro as
  `items[0]`: no title, the opener as its picture. §20 made an untitled item
  an extra after the list, so the intro became an entry with an empty title
  and an empty frame of its own, placed first (a snippet list keeps page
  order), and its paragraphs were the first item's copy. With the frames
  numbered in order that frame would have been entry 1 and every picture
  would have landed one entry down.
- **Rules now.** A number at the front of a title counts as the entry number
  only if every such number is no higher than the count of entry frames; if
  any is (a year, a price, a power figure), no title number is used and the
  frames are numbered in order, as a snippet list is. An untitled item before
  the first titled one, with no heading of its own, is lead copy: its
  paragraphs go above entry 1 as plain body (`leadParts`), it gets no frame,
  and its picture is the opener. Untitled items after a titled one are still
  extras (§20). `parseListicleItems` now returns `itemEntries` (the entry per
  page item, null for lead copy) and `parseFromUrl` keys the pictures by it.
- **Checked:** the page's JSON through the engine gives 15 entries numbered
  1–15, two lead paragraphs, 16 frames, pictures keyed 1–15 and the opener
  unkeyed; `assignSlots` on the article's own JSON fills all 16 frames in
  order; a "3. / 2. / 1." countdown and §20's numbered-on extras are
  unchanged.
- **Shipped:** `publish-plugin.sh dev` and `promote`, 2026-12-08.

## 24. Photography credit came out as a crosshead, not in the byline (FIXED 2026-12-16)

- **Seen:** "First Drive eBay Porsche Boxster S" (101799), Ad-hoc AN+ Articles,
  from the WhatsApp export of 16 Dec 2026. The doc has
  "**Words:** Joe Holding ⏎ **Photography:** Joseph Harding" in one paragraph.
  The line break split it in two; "Words:" was read as the byline, but
  "Photography:" is not a label the engine knew, so its bold run became a
  crosshead with the name as body, below the Follow block. Benn: it has
  happened a couple of times.
- **Rule now (Benn):** picture credits go in the same block as the byline,
  one line each, label bold and names regular. Studio's own articles do it
  this way ("005 tg tech One To Watch - Porsche Boxster BEV" (29673):
  "Words: … ⏎ ILLUSTRATION: …", a "\n" inside the author text).
- **How:** a `credit` label (photography, photographer, photos, pictures,
  pics, images, illustration, illustrator, each with an optional "by") is
  read only when a name follows on the same line: no link, no digits, a
  capital first, ten words at most. So "Pictures: <Dropbox link>" and
  "Pictures: see Dropbox" stay copy as before. Credits collect in
  `meta.credits` as `{ label, name }`; the label is written "Photography:"
  or "Illustration:", like "Words:". `setAuthor` puts them under the byline.
  A label with its name on the next line is not handled: it stays copy.
  The credit is not shown in the Check stage's fields; it travels with the
  parsed doc.
- **Checked:** the Boxster doc gives byline "Words: Joe Holding ⏎ Photography:
  Joseph Harding", first crosshead "What's this?", and the name nowhere in the
  copy; "Words / Photos by / Illustration" gives three lines; a numbered list
  picks the credit up too; a byline with no credit is unchanged.
- **Shipped:** `publish-plugin.sh dev` and `promote`, 2026-12-16 (build 0c1d266a).

## 25. Countdown list with one unnumbered entry: every picture flipped to its mirror entry (FIXED 2026-12-17, not yet published)

- **Seen:** "Every 2026 F1 driver ranked" (102009), dossier "ad hoc Every 2026
  F1 driver… ranked" (101900), Ad-hoc AN+ Articles, built from the Word doc on
  17 Dec 2026. The list counts down 22 → 1; the pictures are named
  "1-Esteban-Ocon.jpg" … "22-Max-Verstappen.jpg" (numbered the other way).
  `decideEntries` matched them by name correctly (the "Placed by its name"
  comments are right), yet 22 Esteban Ocon showed "22-Max-Verstappen" (102008)
  and 15 Nico Hulkenberg showed "15-Oscar-Piastri" (102001). Benn: it looks as
  if the numbers beat the names again.
- **Cause:** in the doc the last entry is "Max Verstappen" with no "1", so it
  is not an entry and has no frame: 21 frames, titles numbered 22–2. §23's
  safeguard dropped every title number because 22 is more than 21 frames,
  and the frames were then numbered 1–21 from the top. In a countdown that
  puts each name-matched picture on its mirror entry (entry N got the picture
  for 23 − N), which happens to equal the file number.
- **Rule now (Benn):** keep the numbers from the titles, ignore the file
  number, go by the name. A title number counts as an entry number when none
  is more than two above the count of entry frames, so one or two entries
  that lost their number do not throw the rest away. Years, prices and power
  figures (§23) are still far above and still dropped.
- **Checked:** the article's 21 titles and 23 picture names through
  `decideEntries` and `assignSlots`: 19 frames get the right driver (was 0);
  19 Alexander Albon and 14 Oliver Bearman stay empty with their pictures in
  the Dossier, because "4-Alex-Albon" and "9-Olliver-Bearman" share no word
  with their titles and these file numbers are not trusted (the AI's reading
  of the picture would place them in a real run). "22-Max-Verstappen" has no
  entry to go to while "1 Max Verstappen" is not numbered in the doc.
- **Not done:** the unnumbered "Max Verstappen" line is still not read as
  entry 1; the AI flags it ("Top entry has no rank number").
