# Postie product site

The current [product site](https://postie.darkice.au) is maintained in a separate website project. The files in this directory are an earlier design. Editing them or releasing the npm package does not update the live site.

For an approved website change, use the website project's launch checkout. Update its static pages in `public/`, run `node test/browser.mjs` and follow its `OPERATIONS.md` to deploy the website Worker with Wrangler. Check the home page, [guides](https://postie.darkice.au/guides), [support](https://postie.darkice.au/support) and [privacy](https://postie.darkice.au/privacy) after deploying. Check the guide and home page against the [latest stable release](https://github.com/darkiceinteractive/postie-mcp/releases/latest).

The [install link](https://postie-mcp.darkice.app/install.md) has its own [Worker](../install-link/README.md). Its root returns 404 by design. When changing installation instructions, follow the [release order](../docs/release.md#release-order) and check the Markdown at `/install.md` separately.
