#!/usr/bin/env node
/**
 * docx-to-html-node.js
 *
 * 一键把 docx 转成 HTML（保留样式、图片内嵌）。
 * 要求：Node 18+ 或等效环境
 *
 * 使用说明：
 *  1. 安装依赖：
 *     npm init -y
 *     npm install mammoth express multer commander fs-extra
 *  2. 运行（命令行）：
 *     node docx-to-html-node.js convert ./input.docx ./output.html
 *  3. 运行（作为 HTTP 服务）：
 *     node docx-to-html-node.js serve --port 3000
 *     然后在浏览器访问 /upload 上传 docx，会返回转换后的 HTML
 *
 * 说明：
 *  - 我用 mammoth 做转换：它对文字、段落、标题、表格和图片支持较好，并且支持自定义 styleMap 映射
 *  - 图片会内嵌为 base64（保证 HTML 单文件可移植）
 *  - 对 "样式完美还原" 有局限：Word 的复杂布局（文本框、复杂页眉/页脚、某些自定义样式）可能无法 100% 一致。
 *
 * 可扩展点：导出外部 CSS、把图片写成文件而不是内嵌、支持 DOC (旧格式) 或使用 libreoffice 做更严格渲染。
 */

/** 注意事项
* 使用库：mammoth（负责 docx -> HTML）、express + multer（可选的文件上传服务）、commander（CLI）、fs-extra（文件操作）。
* 图片内嵌为 base64，输出的 HTML 是单文件，便于传输/查看。
* 通过 styleMap 实现 Word 样式到 HTML 的映射（提供默认映射，可传入自定义映射文件）。
* 对复杂 Word 布局（文本框、复杂页眉页脚、复杂段落边框、某些自定义字体/样式）可能无法 100% 还原 —— 对这些场景建议使用 headless LibreOffice / unoconv 做“渲染式”转换（但体积与依赖复杂）。
*/

import fs from "fs-extra";
import path from "path";
import mammoth from "mammoth";
import { Command } from "commander";
import express from "express";
import multer from "multer";

const program = new Command();

// 默认 styleMap：把 Word 的样式映射为常用 HTML 标签或 class
const defaultStyleMap = [
  "p[style-name='Title'] => h1.title:fresh",
  "p[style-name='Subtitle'] => h2.subtitle:fresh",
  "p[style-name='Heading 1'] => h1:fresh",
  "p[style-name='Heading 2'] => h2:fresh",
  "p[style-name='Heading 3'] => h3:fresh",
  "p[style-name='Caption'] => p.caption:fresh",
  "r[style-name='Emphasis'] => em",
  "r[style-name='Strong'] => strong",
  // 默认保留段落样式为 p
  "p[style-name='Normal'] => p",
];

// 生成基础 CSS（可根据需要扩充）
function generateBaseCss() {
  return `/* 基础样式：可按需扩展或替换 */
body { font-family: -apple-system, BlinkMacSystemFont, 'Helvetica Neue', 'PingFang SC', 'Microsoft YaHei', 'Arial', sans-serif; line-height: 1.6; padding: 18px; }
h1, h2, h3, h4 { margin: 1em 0 0.5em; }
.title { font-size: 28px; font-weight: 700; }
.subtitle { font-size: 20px; color: #666; }
.caption { font-size: 12px; color: #666; }
table { border-collapse: collapse; margin: 0.6em 0; }
table td, table th { border: 1px solid #bbb; padding: 6px 10px; }
img { max-width: 100%; height: auto; }
`;
}

async function convertDocxToHtml(inputFile, outputFile, options = {}) {
  const styleMap = options.styleMap || defaultStyleMap;

  // mammoth 的图片处理：将图片转换成 base64 并返回 data-uri
  const mammothOptions = {
    styleMap,
    convertImage: mammoth.images.inline(async function (element) {
      // element.contentType, element.read()
      const ext = element.contentType.split("/").pop().toLowerCase();
      const buffer = await element.read("base64");
      return { src: `data:${element.contentType};base64,${buffer}` };
    }),
  };

  const buffer = await fs.readFile(inputFile);
  const result = await mammoth.convertToHtml({ buffer }, mammothOptions);

  // result.value 是 HTML 字符串，result.messages 里有转换信息（警告）
  const htmlBody = result.value;
  const warnings = result.messages || [];

  // 组装完整 HTML，embed CSS
  const css = generateBaseCss();
  const docTitle = path.basename(inputFile, path.extname(inputFile));

  const fullHtml = `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>${escapeHtml(docTitle)}</title>
  <style>${css}</style>
</head>
<body>
  <article class="docx-content">
  ${htmlBody}
  </article>

  <!-- 转换警告（如果有） -->
  ${
    warnings.length
      ? `<details style="margin-top:18px;color:#a00"><summary>转换消息 (${
          warnings.length
        })</summary><pre>${escapeHtml(
          JSON.stringify(warnings, null, 2)
        )}</pre></details>`
      : ""
  }
</body>
</html>`;

  await fs.outputFile(outputFile, fullHtml, "utf8");
  return { warnings, outputFile };
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

// CLI
program
  .name("docx-to-html")
  .description("Convert DOCX to HTML (inline images, basic style mapping)")
  .version("1.0.0");

program
  .command("convert")
  .argument("<input>", "input .docx file")
  .argument("<output>", "output .html file")
  .option(
    "-s, --style-map <file>",
    "自定义 styleMap 文件（json 或 txt，每行一个 styleMap 规则）"
  )
  .action(async (input, output, opts) => {
    try {
      const styleMap = opts.styleMap
        ? await loadStyleMapFromFile(opts.styleMap)
        : defaultStyleMap;
      console.log("转换中...", input, "->", output);
      const { warnings } = await convertDocxToHtml(input, output, { styleMap });
      console.log("已输出：", output);
      if (warnings && warnings.length) {
        console.warn("转换消息：", warnings);
      }
    } catch (e) {
      console.error("转换失败：", e);
      process.exit(1);
    }
  });

program
  .command("serve")
  .option("-p, --port <n>", "port", "3000")
  .action(async (opts) => {
    const app = express();
    const upload = multer();

    app.get("/", (req, res) => {
      res.setHeader("Content-Type", "text/html; charset=utf-8");
      res.send(`<h2>DOCX -> HTML 服务</h2>
<form method="post" enctype="multipart/form-data" action="/upload">
  <input type="file" name="docxfile" accept=".doc,.docx" />
  <button>上传并转换</button>
</form>`);
    });

    app.post("/upload", upload.single("docxfile"), async (req, res) => {
      try {
        if (!req.file) return res.status(400).send("请上传 docx 文件");
        // 临时写入磁盘
        const tmpDir = path.join(process.cwd(), ".tmp_docx_uploads");
        await fs.ensureDir(tmpDir);
        const tmpPath = path.join(tmpDir, `upload-${Date.now()}.docx`);
        await fs.writeFile(tmpPath, req.file.buffer);
        const outPath = path.join(tmpDir, `out-${Date.now()}.html`);
        const { warnings } = await convertDocxToHtml(tmpPath, outPath);
        const html = await fs.readFile(outPath, "utf8");
        res.setHeader("Content-Type", "text/html; charset=utf-8");
        res.send(html);
      } catch (err) {
        console.error(err);
        res.status(500).send("转换失败：" + (err && err.message));
      }
    });

    const port = Number(opts.port || 3000);
    app.listen(port, () => {
      console.log(`服务已启动： http://localhost:${port} （POST /upload）`);
    });
  });

program.parse(process.argv);

// helpers
async function loadStyleMapFromFile(file) {
  const content = await fs.readFile(file, "utf8");
  // 如果是 json 数组
  try {
    const parsed = JSON.parse(content);
    if (Array.isArray(parsed)) return parsed;
  } catch (e) {
    // ignore
  }
  // 否则按行读取
  return content
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
}

// End of file
