# coma850/coma850

A collection of Claude Code skills for supercharging your development workflow.

## Available Skills

### ui-ux-pro-max

A comprehensive UI/UX design and implementation skill for Claude Code.

**Triggers on:** "improve the UI", "audit UX", "design a component", "fix accessibility", "create a design system", "make this look better"

**Covers:**
- Visual design audits and improvement recommendations
- Design system creation (colors, spacing, typography, shadows)
- Component design and implementation (React, Vue, plain HTML/CSS)
- Accessibility auditing (WCAG 2.1 AA/AAA compliance)
- Responsive and adaptive layouts (mobile-first)
- Dark mode implementation
- Micro-interactions and animations
- Performance-aware UI patterns

## Installation

Add this skill to your Claude Code project:

```bash
# Copy the skill to your project
cp -r .claude/skills/ui-ux-pro-max /your-project/.claude/skills/

# Or symlink for updates
ln -s /path/to/coma850/.claude/skills/ui-ux-pro-max /your-project/.claude/skills/ui-ux-pro-max
```

Or install globally for all projects:

```bash
cp -r .claude/skills/ui-ux-pro-max ~/.claude/skills/
```

## Usage

Once installed, invoke the skill in Claude Code:

```
/ui-ux-pro-max
```

Or describe your task naturally — Claude will automatically use the skill when
it detects UI/UX-related requests.
