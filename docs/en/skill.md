---
title: SKILL.md
outline: false
---

<script setup>
import Skill from '../.vitepress/theme/Skill.vue'
</script>

# Set up BM Office with AI

Copy the instructions below into a coding assistant that has access to your project. Add one of the requests below or describe your own feature.

<Skill />

## Example requests

**Embed an editor**

```text
Add an Office page to this app. Let me pick a local DOCX, RTF, XLSX or PPTX, edit it and download a copy. Test with a sample and tell me how to open the page.
```

**Read an Excel file**

```text
Use ExcelRows to read the first sheet of an XLSX file and preview ten rows. Keep the editor out of the bundle.
```

## Reuse the skill

For assistants that support skills, save the download as `bm-office/SKILL.md` in the assistant’s skills directory. For Codex, use `~/.codex/skills/bm-office/SKILL.md`. In a new session, mention `$bm-office` with your request.

[Read the integration guide →](./guide)
