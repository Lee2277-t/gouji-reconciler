# Gouji Reconciler (`gouji-reconciler`)

[中文说明](README.md) · **English** · [Live Demo](https://lee2277-t.github.io/gouji-reconciler/) · [Releases](https://github.com/Lee2277-t/gouji-reconciler/releases/latest)

Offline single-page HTML tool for three-way tie-outs across **sub-ledgers → trial balance → financial statements**, flagging variances, unmapped accounts, and one-sided items in one view.

Runs 100% locally in your browser with zero uploads and zero installation.

![Gouji Reconciler UI](docs/preview.png)

## 3-Step Demo

![Built-in sample demo](docs/demo.gif)

## Why Use It

- **Prevents silent mapping errors**: Surfaces omitted accounts, double-counted parent/leaf accounts, and sign flips.
- **Full lineage**: Every statement line traces back to the accounts contributing to it; unmapped accounts are listed separately.
- **Broad export support**: Parses trial balance layouts from Kingdee, Yonyou, SAP, and generic Excel exports; reports debit/credit imbalances transparently without blocking partial exports.

> Reconciliation helper only; it does not replace audit judgment or serve as audit evidence.

## Quick Start

Open **[online demo](https://lee2277-t.github.io/gouji-reconciler/)**, or download the ZIP from [Releases](https://github.com/Lee2277-t/gouji-reconciler/releases/latest) and double-click `index.html`.

## License

[MIT](LICENSE) © 2026 LeeConstantine
