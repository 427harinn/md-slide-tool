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

Use this pattern when no design rough or detailed design instructions are supplied. The producer decides the presentation structure, each slide's composition, and element placement from the purpose, source material, audience, and template. Do not stop to ask about preferences that the user has not stated. Choose lists or tables when they serve the message or are requested; do not default to bullet-only slides. Make reasonable design decisions and do not invent facts.

### B. Specified design

Preserve the explicitly decided structure, wording, composition or notes. Decide only unspecified parts using pattern A. If an adjustment to a decided element is necessary to fit or render it, record what changed and why.

## Decision sequence

Before writing QMD, decide:

1. Purpose, audience, and overall flow.
2. Each page's role and the information needed to fulfill it.
3. Composition, main element, grouping, text hierarchy, alignment, and what placement communicates.
4. Materials, wording, assets, region sizes, and whitespace that support that composition.
5. Presenter notes and transitions.

Record the design and selected materials before authoring QMD. Refine these decisions together when needed; do not decide the design ad hoc while arranging elements.

## Template materials

Use the active template's master, theme, palette, styles and sample deck as evidence. Record the deck-level inventory of applicable card fills, outline colors and widths, corner treatment, arrows, dividers, color roles, fonts and text roles. Select materials according to the planned page roles; unused material categories need not be forced into the deck.

Use the selected materials by default. Do not delegate an available material choice to renderer defaults or guessed semantic colors. Add only a missing role, matching the closest existing material's color role, line weight, corner treatment and typography. A departure is permitted only for a named purpose, such as hierarchy, contrast, relief from monotony or decided-design fidelity, and only to the extent needed. Record additions and departures with their reasons before implementation.

Personal preferences are inputs to the current request, not global design defaults. No fixed arrow thickness, card fill, alignment distribution, whitespace ratio or illustration frequency is prescribed.

## Select and organize information

- Select information for the presentation; do not treat the source as text that only needs shortening.
- Decide what the audience should understand on each page. Group and classify information at a useful level of detail.
- Decide what to show to explain the point before deciding what to write on the slide.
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
- Use a short noun phrase that names the topic as the title.

## Images and other assets

- Check the source's usage terms before using a free asset.
- Record its source, creator, and license in presenter notes or another project record.
- Do not use unrelated assets to fill whitespace. If no suitable asset is available, leave it out and report that choice.
- Follow the user's instructions about whether AI-generated images may be used.
- Keep each image's original aspect ratio; crop it to fill a frame instead of stretching it.

## Presenter notes

The user can specify notes for every page, no notes, selected pages only, or another scope. If no scope is specified, the default is to write notes for every page. When notes are requested, connect each page to the pages before and after it, and retain necessary information that is not shown on screen.

Put detailed reasons, sources, and calculation conditions in presenter notes when they are needed for the talk, rather than adding them to every slide.

## Objective automated checks

Automated design-related checks should warn only about issues they can identify objectively, such as text overflow, suspected unnatural line breaks, overlapping elements, out-of-bounds elements, missing images, or unintended text shrinking. Do not automatically score design quality from whitespace ratios, image occupancy ratios, or similar aesthetic proxies. Human visual review decides whether a design communicates well.

## Test separation

- **A. Tool behavior:** machine-check generation, importing, images, notes, and other functional accuracy.
- **B. Guide adherence:** use representative samples to check that production follows instruction, preference, template, and general-guide priority, and uses the appropriate production pattern.
- **C. Design quality:** evaluate with human visual review. Do not make this an automated pass/fail judgment.

## Final visual review

After production, a reviewer other than the producer (for example, an independent agent) must inspect every page. At audit start, the reviewer must independently retrieve `template_info`, inspect its sample deck when available, and read this guide, [`AI_DECK_WORKFLOW.md`](AI_DECK_WORKFLOW.md), and the returned `get_creation_guide`; the producer's summary or compliance claim is not evidence. Compare the actual saved QMD and every page preview with those sources, and inspect actual PPTX styles when needed to resolve a mismatch. Review the full sequence as well as individual pages, and report findings page by page using this checklist:

- [ ] **Material match:** Compare card fills, outline colors and widths, corner treatment, arrow and divider styles, color roles, fonts, and font sizes with the inventory and template. For every difference, state the material value versus the actual value and the stated purpose. For added materials, confirm the role was absent and the treatment matches the closest material.

- [ ] **Monotony:** Does the sequence repeat the same composition without a reason, or does each page's layout serve its message?
- [ ] **Whitespace balance:** Is whitespace distributed intentionally, so that the message, grouping and balance are clear; flag empty or cramped regions only when they undermine the composition or readability?
- [ ] **Text hierarchy:** Are the main point and supporting text clearly distinguished by weight, size, or color, rather than all text having the same emphasis?
- [ ] **Alignment:** Is alignment chosen by role (for example, centered headings or short labels, left-aligned explanations) and consistent within each group?
- [ ] **Accent reason:** Does every accent shape or color have a clear purpose, such as relieving monotony or marking a key point? Flag decorative accents with no reason, and accents used on every page by default.
- [ ] **Overlaps:** Do any elements overlap unintentionally, including numbers, labels, arrows, or captions covering text or card borders?
- [ ] **Overflow and bounds:** Does any text overflow its box, break unnaturally mid-word, shrink unintentionally, or extend beyond the slide or its card?
- [ ] **Image display:** Does every image actually appear, with the intended crop and aspect ratio, and without unintended reuse of the same image?
- [ ] **Master elements:** Are template master elements such as logos, copyright notices, and page furniture visible and not covered or hidden by added shapes?
- [ ] **Repeated supplementary text:** Are supplementary lines, summaries, or catchphrases repeated on every page without adding information?
- [ ] **Titles and notes:** Is each title a short phrase naming the topic, and do presenter notes (when required) connect each page to the previous and next pages?

For each failed item, report the slide number, element, evidence and applicable material or rule, actual state, and correction. If a problem is found, update the same `deck_id` and have the reviewer inspect every page again against the same checklist. An unexplained material departure fails review. Follow the workflow for repair and completion.

## Composition examples

See [SLIDE_COMPOSITION_EXAMPLES.md](SLIDE_COMPOSITION_EXAMPLES.md) for optional composition and QMD syntax examples. MCP clients can retrieve it with `get_creation_guide(include_examples=True)`.
