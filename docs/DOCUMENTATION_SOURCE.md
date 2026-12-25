## Documentation source / 文档统一来源

Edit shared facts in `docs/project-docs.json` and platform-specific wording in
`docs/readme-templates/`. Run `python scripts/render_project_docs.py`
to regenerate the documented outputs; `--check` verifies them without writing.
GitHub Actions validates on pull requests and regenerates tracked documents on
the default branch. Do not edit generated documents directly.

在 `docs/project-docs.json` 更新共用事实，在 `docs/readme-templates/`
维护各平台的表达模板。执行 `python scripts/render_project_docs.py`
生成各平台文档；`--check` 仅校验，不写文件。默认分支上的 Actions
自动更新已纳入版本管理的生成文档；请勿直接编辑生成结果。
