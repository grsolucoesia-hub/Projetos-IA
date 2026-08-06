---
name: Executive Ledger
colors:
  surface: '#f9f9f9'
  surface-dim: '#dadada'
  surface-bright: '#f9f9f9'
  surface-container-lowest: '#ffffff'
  surface-container-low: '#f3f3f4'
  surface-container: '#eeeeee'
  surface-container-high: '#e8e8e8'
  surface-container-highest: '#e2e2e2'
  on-surface: '#1a1c1c'
  on-surface-variant: '#43474e'
  inverse-surface: '#2f3131'
  inverse-on-surface: '#f0f1f1'
  outline: '#74777f'
  outline-variant: '#c4c6cf'
  surface-tint: '#476083'
  primary: '#000613'
  on-primary: '#ffffff'
  primary-container: '#001f3f'
  on-primary-container: '#6f88ad'
  inverse-primary: '#afc8f0'
  secondary: '#446464'
  on-secondary: '#ffffff'
  secondary-container: '#c6e9e9'
  on-secondary-container: '#4a6a6a'
  tertiary: '#040608'
  on-tertiary: '#ffffff'
  tertiary-container: '#1c1f22'
  on-tertiary-container: '#84878a'
  error: '#ba1a1a'
  on-error: '#ffffff'
  error-container: '#ffdad6'
  on-error-container: '#93000a'
  primary-fixed: '#d4e3ff'
  primary-fixed-dim: '#afc8f0'
  on-primary-fixed: '#001c3a'
  on-primary-fixed-variant: '#2f486a'
  secondary-fixed: '#c6e9e9'
  secondary-fixed-dim: '#abcdcd'
  on-secondary-fixed: '#002020'
  on-secondary-fixed-variant: '#2c4c4c'
  tertiary-fixed: '#e0e2e6'
  tertiary-fixed-dim: '#c4c7ca'
  on-tertiary-fixed: '#191c1f'
  on-tertiary-fixed-variant: '#44474a'
  background: '#f9f9f9'
  on-background: '#1a1c1c'
  surface-variant: '#e2e2e2'
typography:
  headline-lg:
    fontFamily: Inter
    fontSize: 24px
    fontWeight: '700'
    lineHeight: 32px
    letterSpacing: -0.02em
  headline-md:
    fontFamily: Inter
    fontSize: 18px
    fontWeight: '600'
    lineHeight: 24px
    letterSpacing: -0.01em
  body-lg:
    fontFamily: Inter
    fontSize: 16px
    fontWeight: '600'
    lineHeight: 22px
  body-md:
    fontFamily: Inter
    fontSize: 14px
    fontWeight: '400'
    lineHeight: 20px
  body-sm:
    fontFamily: Inter
    fontSize: 12px
    fontWeight: '400'
    lineHeight: 18px
  label-caps:
    fontFamily: Inter
    fontSize: 11px
    fontWeight: '700'
    lineHeight: 16px
    letterSpacing: 0.05em
rounded:
  sm: 0.125rem
  DEFAULT: 0.25rem
  md: 0.375rem
  lg: 0.5rem
  xl: 0.75rem
  full: 9999px
spacing:
  container-margin: 20px
  section-gap: 24px
  element-gap: 12px
  list-item-gap: 8px
---

## Brand & Style
The design system is engineered for the high-stakes environment of finance and corporate strategy. The brand personality is authoritative, precise, and meticulously organized. It prioritizes information density and legibility over decorative flourishes, evoking a sense of institutional reliability and professional maturity.

The visual style is **Minimalist and Structured**. It utilizes a rigorous grid system and clear typographic hierarchies to convey expertise. By stripping away non-essential elements, the design system ensures that the candidate's achievements and data points remain the primary focus, creating an atmosphere of "quiet confidence" suitable for executive-level review.

## Colors
The palette is rooted in traditional financial semiotics. **Deep Navy (#001F3F)** serves as the primary anchor, used for headings and key branding elements to project stability. **Professional Slate (#2F4F4F)** provides a sophisticated secondary tone for subheadings and descriptive text, offering enough contrast to maintain hierarchy without being as harsh as pure black.

**Crisp White** is the foundational canvas, ensuring maximum "breathability" in a content-heavy document. A soft gray tertiary tone is utilized for subtle dividers and background fills to separate distinct resume sections without breaking the flow of the document.

## Typography
This design system employs **Inter** exclusively to leverage its exceptional legibility and neutral, systematic appearance. The type scale is optimized for mobile consumption, where vertical space is at a premium but clarity cannot be sacrificed.

- **Headlines:** Use Deep Navy. The `headline-lg` is reserved for the candidate's name. `headline-md` marks major sections (Experience, Education).
- **Body:** Use Professional Slate for `body-md` to ensure long-form bullet points are easy on the eyes. Use `body-sm` for dates and locations.
- **Labels:** The `label-caps` style is used for "meta" information like skills or certifications to provide a distinct visual break from prose.

## Layout & Spacing
The layout follows a **Fixed Mobile Grid** logic, optimized for a single-column vertical scroll. Since the output is a resume, the "scannability" of the timeline is paramount.

- **Margins:** A consistent 20px horizontal margin ensures text doesn't feel cramped against the screen edges.
- **Vertical Rhythm:** Sections are separated by a 24px gap. Within a section (e.g., a specific job entry), elements like the title, company name, and bullet points are grouped with 8px to 12px gaps to maintain a tight association.
- **Alignment:** All text is left-aligned to mirror standard document reading patterns. No center-alignment is used, maintaining the "structured" professional aesthetic.

## Elevation & Depth
In keeping with the minimalist finance aesthetic, this design system eschews shadows and blurs. Depth is created through **Tonal Layers** and **Low-contrast outlines**.

- **Surfaces:** The primary background is white. Secondary information (like a "Technical Skills" block) may sit on a very light gray (#F9FAFB) background to provide subtle containment.
- **Dividers:** Fine, 1px horizontal lines in the tertiary color are used to demarcate major sections.
- **Interactions:** Any interactive elements (like a "Download PDF" button or contact link) should not use elevation; instead, use a solid color fill to indicate "pressability."

## Shapes
The shape language is conservative and sharp. A **Soft (0.25rem)** roundedness is applied to buttons and tags to prevent the UI from feeling aggressive, while maintaining the structural integrity of a professional document. 

- **Primary Elements:** Use `rounded-sm` (4px).
- **Tags/Pills:** Use `rounded-lg` (8px) for a slightly softer look on skills or certifications to differentiate them from functional blocks.

## Components
Consistent component application reinforces the "authoritative" nature of the resume.

- **Experience Cards:** Not traditional cards with shadows, but rather grouped text blocks separated by a vertical 2px "track" line in the margin to indicate a timeline.
- **Action Buttons:** Large, full-width buttons for mobile tap-targets. Background: Deep Navy; Text: White; Typography: `body-lg`.
- **Skill Chips:** Minimalist borders (1px) using Professional Slate or a light gray fill with `label-caps` text. No icons within chips.
- **Input Fields (Contact Form):** Minimalist "bottom-border only" or thin 1px gray borders. Focus state uses a 2px Deep Navy bottom border.
- **Data Points:** For metrics (e.g., "$20M Portfolio"), use `headline-md` in Deep Navy to make financial achievements pop from the slate-colored body text.