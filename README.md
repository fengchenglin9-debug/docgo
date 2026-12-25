# DocGo 文档生成网站

Word / Excel / PPT 一站生成的独立网站，脱离任何 App，浏览器打开网址即可用。

## 功能

- **Word**：粘贴原文，润色/纠错/深度改写/降重/扩写/缩写（前后对比、绿色标改动），
  模板（课程论文/实验报告/通知公文/总结心得）+ 自定义模板保存（浏览器本地），
  字体/字号/行距/页边距/页眉/页码设置，粘贴老师格式要求自动识别，纸面预览，下载 .docx
- **Excel**：描述需求生成表格结构（成绩/考勤/预算/名单/库存等，含总分/平均公式），
  粘贴数据读入，表格可编辑，自动合计/平均行，柱状/折线/饼图预览并嵌入文件，下载 .xlsx
- **PPT**：主题+页数+风格生成大纲（5 种配色），大纲可编辑，预览，下载 .pptx（含演讲备注）
- **文件上传**：docx / pdf / xlsx / pptx / txt 读入编辑（扫描版 PDF、老格式 .doc 等会明确提示）
- **参考文献**：GB/T 7714 图书/期刊/学位论文/网页格式生成，缺失标「待补充」，可附 Word 文末
- **一键转格式**：Word 转 PPT 大纲、Excel 图表插入 Word
- **历史记录**：保存在浏览器本地，可重新打开继续编辑
- **联网 AI（可选）**：预置 DeepSeek / 通义千问 / Kimi / 智谱 GLM / OpenAI，
  填自己的 API Key 后润色与大纲走联网模型；Key 只存页面内存，不落盘。
  不填 Key 时用离线规则处理，效果有限。

## 本地运行

需要 Node.js ≥ 18。

```bash
npm install
npm start
# 打开 http://localhost:3000
```

## 部署到 Render（免费拿网址）

1. 把本目录代码上传到 GitHub 仓库（网页拖拽即可，注意 `public/index.html` 的目录结构）
2. 注册 [Render](https://render.com)（可用 GitHub 登录）→ New → Web Service → 连接该仓库
3. Build Command 填 `npm install`，Start Command 填 `npm start`，选 Free 档
4. 部署完成得到 `https://xxx.onrender.com` 网址，发给别人即可使用

注意：Render 免费档闲置约 15 分钟会休眠，首次打开需等约 1 分钟唤醒。
本站无服务端数据存储（模板/历史在浏览器本地，API Key 不落盘），重启不丢数据。

## 技术说明

- Node.js 内置 http 服务，端口读 `PORT` 环境变量
- 依赖：`docx` / `exceljs` / `pptxgenjs`（生成 Office 文件），其余零依赖
- 上传文件解析为手写 zip/XML 解析；图表为服务端手写 PNG 绘制嵌入
