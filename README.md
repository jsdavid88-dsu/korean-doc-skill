# korean-doc

Korean document full toolkit skill for [Claude Code](https://claude.com/claude-code).

Combines **kordoc** (reading/parsing) + **pyhwpx** (writing/template) for complete Korean document automation.

## Features

- **Read**: Parse HWP, HWPX, PDF, XLSX, DOCX to Markdown (via kordoc)
- **Write**: Create new HWP documents programmatically (via pyhwpx)
- **Template**: Open existing forms, fill fields, preserve formatting (via pyhwpx)
- **Convert**: PDF to HWP, document comparison, batch processing
- **Pitfall Guide**: Real-world gotchas from 7+ years of Korean government document handling

## Install

### As a Claude Code skill

```bash
# Copy SKILL.md to your skills directory
mkdir -p ~/.claude/skills/korean-doc
cp SKILL.md ~/.claude/skills/korean-doc/
```

### Dependencies

```bash
# kordoc (reading/parsing) - cross-platform
npm install -g kordoc pdfjs-dist

# kordoc MCP server (optional, for Claude Code integration)
claude mcp add kordoc -- npx -y kordoc --mcp

# pyhwpx (writing/template) - Windows + Hancom Office only
pip install pyhwpx
```

## What's Inside

| Part | Tool | Purpose | Platform |
|------|------|---------|----------|
| Reading | kordoc | Parse documents to Markdown | Cross-platform |
| New docs | pyhwpx | Create HWP from scratch | Windows + Hancom |
| Templates | pyhwpx | Fill existing forms (preserve style) | Windows + Hancom |

## Key Workflow

```
PDF/DOCX/XLSX ──kordoc──> Markdown ──pyhwpx──> HWP (using template)
```

## Credits

- [kordoc](https://github.com/chrisryugj/kordoc) by chrisryugj
- [pyhwpx](https://github.com/martiniifun/pyhwpx) by martiniifun
- pyhwpx usage guide by 정해솔 (DSU)

## License

MIT
