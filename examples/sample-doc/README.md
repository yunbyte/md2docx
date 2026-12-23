# 示例文档目录

这是一个最小可用的文档目录示例，演示 md2docx 的 Markdown 约定与 doc.toml 配置。

- `meta.md` / `ch01.md` / `ch02.md` / `refs.md` — 内容文件
- `figures/sample-figure.png` — 示例图片
- `doc.toml` — 文档级配置

注意：`doc.toml` 里的 `profile = "example-numbered"` 指向仓库自带的**结构示例档案**，
其地标文本（前言/结语/参考资料等）是为演示档案结构而拟的。要把本示例构建成
docx，需要一份“标题与档案地标一致”的模板：

```bash
md2docx all --doc-dir examples/sample-doc --template 你的模板.docx
```

如果你的模板地标与示例不同（大概率如此），按 `docs/profile-reference.md`
把示例档案复制一份并改掉地标/样式即可；或者直接参考两份真实文档目录的做法。
