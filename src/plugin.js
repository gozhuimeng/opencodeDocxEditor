import { Plugin } from "@opencode/plugin"
import { PLUGIN_ID, PLUGIN_VERSION } from "./constants.js"
import { createDocxTools } from "./tools.js"

/**
 * OpenCode V2 plugin setup. Registers the "docx" namespace tools:
 * docx_create, docx_read, docx_edit, docx_rewrite, docx_append_markdown,
 * docx_add_table, docx_add_image, docx_export_pdf, docx_render_page.
 *
 * @param {{ createTools?: typeof createDocxTools, logger?: { log?: Function } }} [dependencies]
 */
export function createDocxPluginSetup({ createTools = createDocxTools, logger = console } = {}) {
  return async function setup(ctx) {
    const baseDir = ctx?.location?.directory
    if (typeof baseDir !== "string" || !baseDir) {
      throw new Error("opencode-docx-editor: ctx.location.directory is required to resolve document paths")
    }
    const tools = createTools({ baseDir, config: ctx.options || {} })
    await ctx.tool.transform((editor) => {
      editor.namespace({
        name: "docx",
        description:
          "Create, read, batch-edit (formatting-preserving), rewrite and visually verify Word documents (.docx; legacy .doc read-only). " +
          "Typical loop: docx_create -> docx_append_markdown / docx_edit / docx_add_table / docx_add_image -> docx_read to verify structure and block indices -> " +
          "docx_render_page to inspect the rendered pages as images and fix layout -> docx_export_pdf when a PDF is needed.",
      })
      for (const tool of tools) {
        // docx_render_page is exposed as a direct tool (codemode: false): in OpenCode V2,
        // a tool invoked inside Code Mode `execute` returns only its text projection to the
        // model, so image attachments would never reach the model. Direct tool calls relay
        // the text + image file parts (base64 data URLs) as model-visible attachments.
        const codemode = tool.name !== "render_page"
        editor.add({ ...tool, options: { namespace: "docx", codemode } })
      }
    })
    logger?.log?.(`[opencode-docx-editor] loaded v${PLUGIN_VERSION} (namespace docx, ${tools.length} tools) from ${baseDir}`)
  }
}

export default Plugin.define({
  id: PLUGIN_ID,
  setup: createDocxPluginSetup(),
})
