---
name: ui-ux-pro-max
description: >
  Comprehensive UI/UX design and implementation skill. Use when the user wants
  to design, audit, improve, or implement UI components, design systems, or
  user experiences. Covers design principles, accessibility, responsive design,
  component architecture, animations, and visual polish. Trigger on requests
  like "improve the UI", "make this look better", "audit UX", "design a
  component", "fix accessibility", or "create a design system".
---

# UI/UX Pro Max Skill

A comprehensive workflow for designing, auditing, and implementing world-class
user interfaces and experiences.

## Overview

This skill handles the full spectrum of UI/UX work:
- Visual design audits and improvements
- Component design and implementation
- Design system creation and maintenance
- Accessibility (WCAG 2.1 AA/AAA) compliance
- Responsive and adaptive layouts
- Micro-interactions and animations
- Typography, color, and spacing systems
- Performance-aware UI patterns

---

## Workflow

Make a todo list for all applicable tasks in this workflow, then work through
them one at a time.

### 1. Understand the Stack and Context

Before touching any design or code, gather context:

```bash
# Identify framework and styling approach
find . -name "package.json" -maxdepth 2 | head -5
cat package.json 2>/dev/null | grep -E '"dependencies"|"devDependencies"' -A 40 | head -50

# Find existing design tokens / theme files
find . -type f \( -name "theme.*" -o -name "tokens.*" -o -name "variables.*" -o -name "tailwind.config.*" \) 2>/dev/null | grep -v node_modules | head -10

# Find component library
find . -type d -name "components" 2>/dev/null | grep -v node_modules | head -5
```

Determine:
- **Framework**: React, Vue, Svelte, Angular, plain HTML
- **Styling**: Tailwind CSS, CSS Modules, styled-components, Sass, plain CSS
- **Component library**: shadcn/ui, MUI, Chakra, Radix, Headless UI, none
- **Design tokens**: Existing color/spacing/type scales

### 2. Audit the Existing UI (if applicable)

For audit requests, systematically evaluate:

#### Visual Hierarchy
- Is the most important content visually prominent?
- Is there a clear F-pattern or Z-pattern reading flow?
- Does spacing guide the eye appropriately?

#### Color & Contrast
- Check contrast ratios (WCAG AA = 4.5:1 for text, 3:1 for large text)
- Is color used consistently (brand, semantic: error/warning/success/info)?
- Does it work in light AND dark mode?

#### Typography
- Is there a clear type scale (e.g. 12/14/16/20/24/32/40/48px)?
- Max 2-3 font families; consistent weight usage
- Line height 1.4–1.6 for body, tighter for headings
- Max ~65-75 characters per line for readability

#### Spacing & Layout
- Is there a consistent spacing scale (4px base: 4/8/12/16/24/32/48/64)?
- Do components breathe? Avoid cramped padding
- Is the grid consistent (8px grid recommended)?

#### Interaction & Feedback
- Do interactive elements have clear hover/focus/active states?
- Is loading state handled?
- Are empty states designed?
- Are error states clear and actionable?

#### Accessibility
- All interactive elements keyboard-navigable?
- Focus ring visible?
- Images have alt text?
- Form labels associated with inputs?
- ARIA roles/labels where needed?

### 3. Design System Foundation (for new projects or refactors)

#### Color Palette
Define semantic color tokens, not raw hex values:

```css
/* CSS custom properties approach */
:root {
  /* Brand */
  --color-primary-50: #eff6ff;
  --color-primary-500: #3b82f6;  /* main */
  --color-primary-900: #1e3a8a;

  /* Semantic */
  --color-background: #ffffff;
  --color-surface: #f8fafc;
  --color-text-primary: #0f172a;
  --color-text-secondary: #64748b;
  --color-text-disabled: #94a3b8;

  --color-success: #22c55e;
  --color-warning: #f59e0b;
  --color-error: #ef4444;
  --color-info: #3b82f6;

  /* Borders */
  --color-border: #e2e8f0;
  --color-border-strong: #94a3b8;
}
```

#### Spacing Scale (4px base)
```css
:root {
  --space-1: 4px;
  --space-2: 8px;
  --space-3: 12px;
  --space-4: 16px;
  --space-6: 24px;
  --space-8: 32px;
  --space-12: 48px;
  --space-16: 64px;
}
```

#### Type Scale
```css
:root {
  --text-xs: 0.75rem;    /* 12px */
  --text-sm: 0.875rem;   /* 14px */
  --text-base: 1rem;     /* 16px */
  --text-lg: 1.125rem;   /* 18px */
  --text-xl: 1.25rem;    /* 20px */
  --text-2xl: 1.5rem;    /* 24px */
  --text-3xl: 1.875rem;  /* 30px */
  --text-4xl: 2.25rem;   /* 36px */
}
```

#### Radius & Shadows
```css
:root {
  --radius-sm: 4px;
  --radius-md: 8px;
  --radius-lg: 12px;
  --radius-xl: 16px;
  --radius-full: 9999px;

  --shadow-sm: 0 1px 2px rgb(0 0 0 / 0.05);
  --shadow-md: 0 4px 6px rgb(0 0 0 / 0.07), 0 2px 4px rgb(0 0 0 / 0.06);
  --shadow-lg: 0 10px 15px rgb(0 0 0 / 0.1), 0 4px 6px rgb(0 0 0 / 0.05);
}
```

### 4. Component Implementation

When implementing or improving a component, follow this order:

1. **Structure** — semantic HTML first (`<button>`, `<nav>`, `<main>`, etc.)
2. **Accessibility** — ARIA attributes, keyboard handling, focus management
3. **Base styles** — layout, spacing, typography
4. **Visual polish** — color, shadows, borders, radius
5. **States** — hover, focus, active, disabled, loading, error
6. **Responsive** — mobile-first, breakpoints
7. **Animation** — subtle, purposeful motion

#### Button Component Example (React + Tailwind)
```tsx
interface ButtonProps extends React.ButtonHTMLAttributes<HTMLButtonElement> {
  variant?: 'primary' | 'secondary' | 'ghost' | 'danger';
  size?: 'sm' | 'md' | 'lg';
  loading?: boolean;
}

const variants = {
  primary: 'bg-blue-600 text-white hover:bg-blue-700 focus-visible:ring-blue-500',
  secondary: 'bg-white text-gray-700 border border-gray-300 hover:bg-gray-50 focus-visible:ring-gray-400',
  ghost: 'text-gray-600 hover:bg-gray-100 hover:text-gray-900 focus-visible:ring-gray-400',
  danger: 'bg-red-600 text-white hover:bg-red-700 focus-visible:ring-red-500',
};

const sizes = {
  sm: 'h-8 px-3 text-sm gap-1.5',
  md: 'h-10 px-4 text-sm gap-2',
  lg: 'h-12 px-6 text-base gap-2.5',
};

export function Button({
  variant = 'primary',
  size = 'md',
  loading,
  disabled,
  children,
  className,
  ...props
}: ButtonProps) {
  return (
    <button
      className={cn(
        'inline-flex items-center justify-center font-medium rounded-lg',
        'transition-colors duration-150',
        'focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-offset-2',
        'disabled:opacity-50 disabled:cursor-not-allowed',
        variants[variant],
        sizes[size],
        className
      )}
      disabled={disabled || loading}
      aria-disabled={disabled || loading}
      {...props}
    >
      {loading && <Spinner className="animate-spin" aria-hidden />}
      {children}
    </button>
  );
}
```

### 5. Accessibility Checklist

Run through these for every component:

- [ ] Semantic HTML element used (`<button>` not `<div onClick>`)
- [ ] `aria-label` or visible label for all interactive elements
- [ ] `aria-describedby` for additional context (error messages, hints)
- [ ] `aria-live` regions for dynamic content updates
- [ ] `role` attribute when semantic element isn't available
- [ ] Keyboard: Tab, Shift+Tab, Enter, Space, Escape, Arrow keys work
- [ ] Focus trap in modals/dialogs
- [ ] Focus restored when modal/popover closes
- [ ] Color contrast ≥ 4.5:1 (text) / 3:1 (large text / UI components)
- [ ] No information conveyed by color alone
- [ ] All images: meaningful `alt` text or `alt=""` if decorative
- [ ] Form inputs: `<label>` with `for`/`htmlFor` or `aria-label`
- [ ] Error messages: `role="alert"` or `aria-live="assertive"`
- [ ] `prefers-reduced-motion` respected for animations

```css
@media (prefers-reduced-motion: reduce) {
  *, *::before, *::after {
    animation-duration: 0.01ms !important;
    transition-duration: 0.01ms !important;
  }
}
```

### 6. Responsive Design

Use a mobile-first approach. Standard breakpoints:

| Name | Min Width | Use case |
|------|-----------|----------|
| sm   | 640px     | Large phones |
| md   | 768px     | Tablets |
| lg   | 1024px    | Laptops |
| xl   | 1280px    | Desktops |
| 2xl  | 1536px    | Large screens |

Responsive patterns:
- Stack on mobile → side-by-side on desktop
- Hamburger menu on mobile → full nav on desktop
- Single column → multi-column grid
- Touch targets: minimum 44×44px on mobile
- Font size: minimum 16px on mobile (prevents iOS zoom)

### 7. Motion & Animation

Principles:
- **Purpose**: Motion should communicate state changes, guide attention, or provide feedback
- **Speed**: UI transitions 150–300ms; entrance animations 200–400ms; never >500ms
- **Easing**: Ease-out for entrances, ease-in for exits, ease-in-out for transformations

Common patterns:
```css
/* Fade in */
@keyframes fade-in {
  from { opacity: 0; }
  to { opacity: 1; }
}

/* Slide up */
@keyframes slide-up {
  from { opacity: 0; transform: translateY(8px); }
  to { opacity: 1; transform: translateY(0); }
}

/* Scale in (for modals, popovers) */
@keyframes scale-in {
  from { opacity: 0; transform: scale(0.95); }
  to { opacity: 1; transform: scale(1); }
}
```

```css
.animate-fade-in { animation: fade-in 200ms ease-out; }
.animate-slide-up { animation: slide-up 250ms ease-out; }
.animate-scale-in { animation: scale-in 200ms ease-out; }
```

### 8. Dark Mode

Use CSS custom properties for seamless dark mode:

```css
:root {
  --bg: #ffffff;
  --surface: #f8fafc;
  --text: #0f172a;
  --text-muted: #64748b;
  --border: #e2e8f0;
}

[data-theme="dark"], .dark {
  --bg: #0f172a;
  --surface: #1e293b;
  --text: #f1f5f9;
  --text-muted: #94a3b8;
  --border: #334155;
}

@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    --bg: #0f172a;
    /* ... */
  }
}
```

### 9. Performance Considerations

- Prefer CSS transitions over JS animations
- Use `will-change: transform` sparingly and only for known animations
- Avoid layout-triggering properties in animations (`width`, `height`, `top`, `left`) — use `transform` and `opacity` instead
- Lazy-load images with `loading="lazy"` and appropriate `width`/`height`
- Use `content-visibility: auto` for long lists/pages
- Font display strategy: `font-display: swap` or `optional`
- Avoid large inline SVGs; use sprites or icon components

### 10. Testing the UI

After implementation:

1. **Visual check**: Open in browser, verify on mobile and desktop viewport
2. **Keyboard test**: Tab through all interactive elements; test Enter/Space/Escape
3. **Screen reader**: Use VoiceOver (Mac), NVDA (Windows), or axe DevTools extension
4. **Contrast**: Use browser DevTools or axe to check contrast ratios
5. **Reduced motion**: Enable in OS settings, verify animations are suppressed
6. **Dark mode**: Toggle and verify all colors adapt correctly
7. **Resize**: Check from 320px to 1920px width

```bash
# Run axe-core if available
npx axe-core http://localhost:3000

# Or install lighthouse CLI
npx lighthouse http://localhost:3000 --only-categories=accessibility
```

### 11. Deliver and Document

After implementing changes:

1. List what was changed and why
2. Note any WCAG violations found and fixed
3. Highlight design decisions made (token choices, component patterns)
4. Call out any remaining issues or future improvements
5. If a design system was created, document the token structure

---

## Quick Reference

### Common Issues and Fixes

| Issue | Fix |
|-------|-----|
| No focus ring | `focus-visible:ring-2 focus-visible:ring-blue-500` |
| Low contrast text | Increase darkness of text or lighten background |
| Cramped layout | Add `gap` / `padding` using the spacing scale |
| Inconsistent radii | Use a single `--radius-*` variable |
| Janky animation | Use `transform`/`opacity` only; add `ease-out` |
| Missing hover state | Add `hover:bg-*` or `hover:opacity-90` |
| No disabled styling | Add `disabled:opacity-50 disabled:cursor-not-allowed` |
| Icon-only button | Add `aria-label="Action name"` |
| Form input no label | Wrap in `<label>` or add `aria-label` |
| Modal no focus trap | Use `@radix-ui/react-dialog` or `focus-trap-react` |

### Tailwind Utility Cheatsheet

```
Layout:     flex, grid, block, inline-flex
Spacing:    p-4, px-6, py-3, m-auto, gap-4, space-y-2
Sizing:     w-full, h-10, min-h-screen, max-w-2xl
Text:       text-sm, font-medium, text-gray-900, leading-relaxed
Color:      bg-blue-600, text-white, border-gray-200
Radius:     rounded-lg, rounded-full
Shadow:     shadow-sm, shadow-md, shadow-lg
Ring:       ring-2, ring-blue-500, ring-offset-2
Transition: transition-colors, duration-150, ease-out
State:      hover:, focus:, focus-visible:, active:, disabled:
Responsive: sm:, md:, lg:, xl:
Dark:       dark:
```
