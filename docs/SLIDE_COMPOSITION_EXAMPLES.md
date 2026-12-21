# Slide Composition Examples

Optional QMD implementation reference, not design rules. These examples illustrate nine composition options and the `slide-elements` contract (`id`, `type`, `x`, `y`, `w`, `h`). Coordinates and sizes are approximate centimeters on a 33.87 × 19.05 cm slide. The layouts, coordinates, sizes, colors, shapes, arrow styles and typography are illustrative, not prescribed defaults. Some style properties are intentionally omitted to isolate syntax; do not copy those omissions into production QMD. Choose the actual composition and explicitly specify applicable material values according to the page role, user instructions and active template, following [SLIDE_DESIGN_GUIDE.md](SLIDE_DESIGN_GUIDE.md). Each fragment is not a complete deck; follow the workflow for notes and image registration.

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

If the selected layout already displays the presentation title, use that title as the sole visible title. Use the remaining space for a distinct subtitle, audience, or introductory visual only as needed. If a dedicated cover layout is available and selected, use its title and subtitle roles without duplicating them in added text elements.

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

When a group has a heading and supporting detail with different roles, consider using a frame and separate text elements. Set the heading and detail's size, weight, color and alignment independently, and size the frame to the combined content. Keep the result visually grouped; do not split text merely to increase the element count.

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

A sequence: use a clear reading order, supported connectors or numbering when they communicate the actual order, and labels sized to fit. A comparison: align corresponding items and place their headings and differences where the audience can compare them directly. These are options, not required layouts.
