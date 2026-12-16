# Slide Design Guide

This guide describes general decisions for creating presentation slides. Follow the request and available template materials first; use this guide only where they leave room for a decision.

## Priority of instructions

Apply these sources in order:

1. The user's explicit instructions.
2. The user's stated preferences, when provided.
3. The template: its master, theme, and sample material.
4. This general guide.

Use a lower-priority source only where it does not conflict with a higher-priority source. A template provides design material; it does not override explicit instructions or stated preferences.

## Choose a production pattern

### A. AI-led design

Use this pattern when no design rough or detailed design instructions are supplied. The producer decides the presentation structure, each slide's composition, and element placement from the purpose, source material, audience, and template. Do not stop to ask about preferences that the user has not stated. Make reasonable design decisions and do not invent facts.

### B. Specified design

Use this pattern when the structure, on-slide wording, composition, or notes have already been decided. Implement those decisions and make only adjustments needed to fit and render them. Do not redesign specified content. If a change is necessary, record what changed and why.

## Decision sequence

Work through these decisions in order:

1. Presentation purpose, audience, and overall flow.
2. Role of each page.
3. For each page, decide the composition, main element, text hierarchy (bold and size), alignment, and what the placement communicates.
4. Information selection, grouping, and level of detail.
5. Related information that belongs together.
6. Assets and on-slide wording.
7. Element size, placement, and whitespace.
8. Presenter notes and transitions to the surrounding pages.
9. Write QMD from these decisions, then compare it with the rendered preview. Do not decide the design ad hoc while arranging elements.

## Select and organize information

- Select information for the presentation; do not treat the source as text that only needs shortening.
- Decide what the audience should understand on each page. Group and classify information at a useful level of detail.
- Decide what to show to explain the point before deciding what to write on the slide.
- Re-select the information the audience needs instead of only shortening the original prose.
- For a progress report, lead with the current state and remaining work. Include history only when it helps explain a decision or outcome.
- Keep supporting detail in presenter notes when it is needed for the talk but would overload the slide.
- Put shared conditions in the title when that makes them apply clearly to the whole page. Do not repeat them in every body item.
- Do not add a supplemental sentence, summary, or catchphrase to every page. Add one only when it serves that page's role.

## Whitespace

Use the full canvas when the content benefits from it; do not confuse using space with filling every part of it. Do not enlarge an element or add an illustration only to reduce empty space. A page with only an image or banner may center it at an appropriate size and retain open space around it.

## Typography and alignment

- Give the main point and its supporting detail different visual weight. Use weight, size, or color as appropriate; avoid making every text element equally heavy and visually flat.
- Choose alignment by the role and length of each element. Centered headings and short labels can work well; explanatory copy is often easier to scan when left aligned. Apply the choice to the content and composition instead of using one alignment everywhere.
- These are general design options, not fixed personal preferences. Follow explicit instructions and the template first, then choose the treatment that makes each page clear.

## Cards, frames, and dividers

Use a card, frame, or divider when it helps the audience recognize a meaningful group or separation. Keep an illustration and its name together in the same group when they describe one item. Text-only frames and strong divider lines are valid when they suit the content. Choose shapes, colors, fills, and line weights to match the template and the user's stated preferences; this guide does not prescribe one visual treatment.

Review the template's colors, shapes, and accents as design evidence, then choose what suits each page's content and role. Use accents when they clarify a key point, separate groups, or keep a page from becoming monotonous; do not scatter them as decoration without a purpose. When the template offers little relevant material, infer suitable forms and colors from its master, theme, and sample. Keep the composition suited to each page, and never cover master logos or notices with shapes.

## Screenshots and titles

- Choose screenshot scope to match the page's purpose: show the whole composition when the overall structure matters, or crop to the relevant control when explaining an operation.
- Keep banners and thumbnails at a size appropriate to their role; avoid enlarging them beyond the information they carry.
- Put conditions shared by all items in the title, then avoid repeating those conditions in the body.
- Use a short noun phrase that names the topic as the title.

## Images and other assets

- Check the source's usage terms before using a free asset.
- Record its source, creator, and license in presenter notes or another project record.
- Do not use unrelated assets to fill whitespace. If no suitable asset is available, leave it out and report that choice.
- Follow the user's instructions about whether AI-generated images may be used.
- Keep each image's original aspect ratio; crop it to fill a frame instead of stretching it.
- For MCP deck generation, `src` accepts either `hero.png` or `images/hero.png`; image payloads and uploads support PNG, JPG, and JPEG. Convert SVG to PNG before use.

## Presenter notes

The user can specify notes for every page, no notes, selected pages only, or another scope. If no scope is specified, the default is to write notes for every page. When notes are requested, connect each page to the pages before and after it, and retain necessary information that is not shown on screen.

Put detailed reasons, sources, and calculation conditions in presenter notes when they are needed for the talk, rather than adding them to every slide.

For QMD, use one `.notes` block on each page that requires notes:

````markdown
## Page title

::: {.notes}
Explain the connection from the previous page and introduce the next point.
:::
````

## Objective automated checks

Automated design-related checks should warn only about issues they can identify objectively, such as text overflow, suspected unnatural line breaks, overlapping elements, out-of-bounds elements, missing images, or unintended text shrinking. Do not automatically score design quality from whitespace ratios, image occupancy ratios, or similar aesthetic proxies. Human visual review decides whether a design communicates well.

## Test separation

- **A. Tool behavior:** machine-check generation, importing, images, notes, and other functional accuracy.
- **B. Guide adherence:** use representative samples to check that production follows instruction, preference, template, and general-guide priority, and uses the appropriate production pattern.
- **C. Design quality:** evaluate with human visual review. Do not make this an automated pass/fail judgment.

## Final visual review

Before QMD is written, the producer must retrieve `get_creation_guide`, then `templates_list`, then `template_info`, and inspect `sample_deck_path` when provided. From the returned materials and sample, record a deck-level inventory of the intended fills, outline colors and widths, corner treatments, arrows, dividers, color roles, fonts, and text roles. For sparse templates, derive only missing roles from the master, theme, and sample deck and record those choices in the same inventory. Use template materials for slide shapes and text styles by default, and write the selected values explicitly on QMD elements. Do not leave available properties to renderer defaults or guess semantic colors when the template defines them. Add a material only when the template lacks the needed role; match its color role, line weight, corner treatment, and typography to the closest existing material. Retain materials wherever they already fit. Depart from the inventory only for a named purpose such as hierarchy, contrast, relief from monotony, or reproducing a decided design, and only as far as that purpose requires. An unexplained departure fails review.

After production, a reviewer other than the producer (for example, an independent agent) must inspect every page. At audit start, the reviewer must independently retrieve `template_info`, inspect its sample deck when available, and read this guide, [`AI_DECK_WORKFLOW.md`](AI_DECK_WORKFLOW.md), and the returned `get_creation_guide`; the producer's summary or compliance claim is not evidence. Compare the actual saved QMD and every page preview with those sources, and inspect actual PPTX styles when needed to resolve a mismatch. Review the full sequence as well as individual pages, and report findings page by page using this checklist:

- [ ] **Material match:** Compare card fills, outline colors and widths, corner treatment, arrow and divider styles, color roles, fonts, and font sizes with the inventory and template. For every difference, state the material value versus the actual value and the stated purpose. For added materials, confirm the role was absent and the treatment matches the closest material.

- [ ] **Monotony:** Does the sequence repeat the same composition without a reason, or does each page's layout serve its message?
- [ ] **Whitespace balance:** Is whitespace distributed intentionally, without a large empty area (for example, an empty lower half) or a cramped area that makes the page hard to read?
- [ ] **Text hierarchy:** Are the main point and supporting text clearly distinguished by weight, size, or color, rather than all text having the same emphasis?
- [ ] **Alignment:** Is alignment chosen by role (for example, centered headings or short labels, left-aligned explanations) and consistent within each group?
- [ ] **Accent reason:** Does every accent shape or color have a clear purpose, such as relieving monotony or marking a key point? Flag decorative accents with no reason, and accents used on every page by default.
- [ ] **Overlaps:** Do any elements overlap unintentionally, including numbers, labels, arrows, or captions covering text or card borders?
- [ ] **Overflow and bounds:** Does any text overflow its box, break unnaturally mid-word, shrink unintentionally, or extend beyond the slide or its card?
- [ ] **Image display:** Does every image actually appear, with the intended crop and aspect ratio, and without unintended reuse of the same image?
- [ ] **Master elements:** Are template master elements such as logos, copyright notices, and page furniture visible and not covered or hidden by added shapes?
- [ ] **Repeated supplementary text:** Are supplementary lines, summaries, or catchphrases repeated on every page without adding information?
- [ ] **Titles and notes:** Is each title a short phrase naming the topic, and do presenter notes (when required) connect each page to the previous and next pages?

For each failed item, report the slide number, element, evidence and applicable material or rule, actual state, and correction. If a problem is found, update the same `deck_id` and have the reviewer inspect every page again against the same checklist. Do not finish with an unexplained failure.

## Composition examples

The examples use the `slide-elements` contract (`id`, `type`, `x`, `y`, `w`, `h`). Coordinates and sizes are approximate centimeters on a 33.87 × 19.05 cm slide. Colors and shapes are illustrative tokens and can be replaced with materials from the active template or the user's preferences. Use only the elements that serve the page's message. Each example is a QMD fragment; give each slide a `.notes` block when notes are required.

### Cover

```slide-elements
- id: cover-title
  type: text
  x: 2.2
  y: 5.0
  w: 20
  h: 2.0
  text: "Presentation title"
  font_size: 34
- id: cover-subtitle
  type: text
  x: 2.2
  y: 7.3
  w: 17
  h: 1.1
  text: "Audience or purpose"
  font_size: 20
```

### Parallel items: illustration and name in one group

```slide-elements
- id: item-a
  type: shape
  shape: round_rect
  x: 2
  y: 4
  w: 8.4
  h: 9
  fill: surface
  line_color: outline
  text: "[illustration]\nPlan"
  font_size: 24
- id: item-b
  type: shape
  shape: round_rect
  x: 12.7
  y: 4
  w: 8.4
  h: 9
  fill: surface
  line_color: outline
  text: "[illustration]\nBuild"
  font_size: 24
- id: item-c
  type: shape
  shape: round_rect
  x: 23.4
  y: 4
  w: 8.4
  h: 9
  fill: surface
  line_color: outline
  text: "[illustration]\nReview"
  font_size: 24
```

### Process flow with arrows

```slide-elements
- id: flow-a
  type: shape
  x: 2
  y: 7
  w: 7
  h: 4
  text: "Collect"
- id: flow-a-to-b
  type: arrow
  x: 9.8
  y: 8.8
  w: 2.8
  h: 0
  arrow_style: line
- id: flow-b
  type: shape
  x: 13
  y: 7
  w: 7
  h: 4
  text: "Decide"
- id: flow-b-to-c
  type: arrow
  x: 20.8
  y: 8.8
  w: 2.8
  h: 0
  arrow_style: line
- id: flow-c
  type: shape
  x: 24
  y: 7
  w: 7
  h: 4
  text: "Act"
```

### Left-right comparison

```slide-elements
- id: compare-left
  type: shape
  x: 2
  y: 5
  w: 13.5
  h: 9
  text: "Option A\nStrength or condition"
- id: compare-right
  type: shape
  x: 18.3
  y: 5
  w: 13.5
  h: 9
  text: "Option B\nStrength or condition"
```

### Two independent flows in upper and lower rows

```slide-elements
- id: upper-flow
  type: shape
  x: 2
  y: 4
  w: 29.8
  h: 4.2
  text: "Flow A: intake → review → decision"
- id: lower-flow
  type: shape
  x: 2
  y: 10
  w: 29.8
  h: 4.2
  text: "Flow B: prepare → deliver → follow up"
```

### Timeline or period band

```slide-elements
- id: period-band
  type: shape
  x: 2
  y: 8
  w: 29.5
  h: 2.4
  text: "Phase 1       Phase 2       Phase 3"
- id: period-detail
  type: text
  x: 2
  y: 11.2
  w: 29.5
  h: 2
  text: "Start and outcome       Milestone       End state"
  font_size: 18
```

### Compare large values

```slide-elements
- id: value-current
  type: text
  x: 3
  y: 5
  w: 11
  h: 4
  text: "72%"
  font_size: 48
- id: value-current-label
  type: text
  x: 3
  y: 9.3
  w: 11
  h: 1.4
  text: "Current"
- id: value-target
  type: text
  x: 19
  y: 5
  w: 11
  h: 4
  text: "90%"
  font_size: 48
- id: value-target-label
  type: text
  x: 19
  y: 9.3
  w: 11
  h: 1.4
  text: "Target"
```

### Screenshot-led page

```slide-elements
- id: screenshot
  type: image
  src: screenshot.png
  x: 2
  y: 3.5
  w: 21
  h: 12
- id: screenshot-context
  type: text
  x: 24.2
  y: 5
  w: 7.5
  h: 6
  text: "Call out the relevant area or action."
```

### Image and text side by side

```slide-elements
- id: feature-image
  type: image
  src: feature.png
  x: 2
  y: 4
  w: 14
  h: 10.5
- id: feature-copy
  type: text
  x: 18
  y: 5
  w: 13
  h: 8
  text: "Explain what the image shows and why it matters."
  font_size: 22
```

## Template materials and composition

Before writing QMD, call `get_creation_guide` → `templates_list` → `template_info` in that order. Inspect `palette`, `theme_palette`, `semantic_styles`, `standard_card_outline`, `materials.shape_and_color_samples`, `fonts`, `text_box_defaults`, and `sample_deck_path`; inspect the sample deck when a path is returned. First record the materials selected for this deck, including applicable card fill, outline color and width, corner treatment, arrow, divider, color roles, fonts, and text roles. For a sparse template, use its master, theme, and sample deck to decide only the roles for which no material exists, then record the resulting inventory before writing pages.

As the default, construct slide shapes and text styles from the selected template materials and state the selected values explicitly in supported QMD properties such as `shape`, `fill`, `line_color`, `line_width`, `arrow_style`, `color`, `font_family`, `font_size`, and `bold`. Use supported shape values to state the corner treatment; do not invent unsupported properties. Do not delegate an available material choice to renderer defaults or inferred semantic colors. Apply selected materials according to page role and content; do not replace materials that already serve the role. Add only a missing role, matching its color role, line weight, corner treatment, and typography to the closest existing material. A departure is permitted only for a named purpose (hierarchy, contrast, relief from monotony, or reproduction of a decided design) and must be limited to what that purpose requires.

Before writing QMD, decide the overall flow and each page's role, composition, main element, text hierarchy, alignment, and the meaning of placement. Create hierarchy between the main point and supporting details with font weight and size. Make headings, key numbers, and important keywords bold when they carry emphasis. Choose alignment by role: centered alignment can help headings, numbers, and short card labels, while longer explanations are usually easier to scan left aligned. Give each region a clear role such as main point, context, flow, or comparison. Size and place regions according to their importance and information amount instead of distributing every part evenly.
