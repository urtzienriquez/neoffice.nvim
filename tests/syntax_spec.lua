-- One syntax for everything with options (doc: neoffice-attributes): "name = value" in braces; a
-- value alone where it can only be one attribute's, written back with its name; the same words
-- everywhere (center or centre, darkgray or darkgrey; on and off); commands as LaTeX's, their braces right
-- after them.
local H = dofile("tests/helpers.lua")
local zip = require("neoffice.zip")
local neo = require("neoffice")
local markup = require("neoffice.markup")
local paras = require("neoffice.paras")
local floats = require("neoffice.floats")
local pages = require("neoffice.pages")
local tables = require("neoffice.tables")
local api = vim.api

describe("a value alone", function()
  it("is the attribute it can only be, in every kind of braces", function()
    assert.same({ align = "justify" }, paras.parse("justify"))
    assert.same({ color = "red", line = "double" }, paras.parse("red, double"))
    assert.same({ line = "1.5" }, paras.parse("1.5"))
    assert.same({ color = "red" }, markup.span_attrs("red"))
    assert.same({ size = "9pt", color = "darkblue" }, markup.span_attrs("9pt, darkblue"))
    assert.same({ float = "center", width = "6cm" }, floats.parse("6cm, centre"))
    assert.same({ orientation = "landscape", size = "A4" }, pages.parse("landscape, A4"))
    assert.same({ width = "full", height = "tall" }, tables.parse("full, tall"))
  end)

  it("that could be several's (a length, in a paragraph's braces) needs its name, and says so", function()
    local attrs, bad = paras.parse("1cm")
    assert.is_nil(attrs)
    assert.truthy(bad:find("1cm alone could be several", 1, true) and bad:find("before = 1cm", 1, true), bad)
  end)

  it("makes a format's line, or a paragraph's own format at its start; words in braces stay words", function()
    local f = markup.para_line("{justify}")
    assert.same({ align = "justify", attrs = {} }, { align = f.align, attrs = f.attrs })
    assert.same({ line = "double" }, markup.para_line("{double}+").attrs)
    assert.is_nil(markup.para_line("{this}"))
    assert.is_nil(markup.para_line("{see above}"))
    local block = markup.block("{justify} Text.")
    assert.equals("justify", block.align)
    block = markup.block("{red} Text.") -- (as a table cell's: its colour)
    assert.equals("red", block.para.color)
    assert.is_nil(markup.block("{this} text.").para)
  end)

  it("is written back with its name, as the language server hints", function()
    assert.equals("<=>", markup.render_para_line(markup.para_line("{justify}")))
    assert.equals("{color = red, line = double}", markup.render_para_line(markup.para_line("{red, double}")))
    assert.equals("color = red", markup.render_span_attrs(markup.span_attrs("red")))
  end)

  it("text that would read as one is escaped", function()
    local line = markup.render({ { text = "{justify} is a word." } }, {})
    assert.equals("\\{justify} is a word.", line)
    assert.is_nil(markup.block(line).para)
  end)
end)

describe("the same words everywhere", function()
  it("centre is center, darkgrey darkgray, as colour is color", function()
    assert.same({ align = "center" }, paras.parse("align = Centre"))
    assert.same({ align = "center" }, paras.parse("centre"))
    assert.same({ float = "center" }, floats.parse("float = centre"))
    assert.same({ position = "center" }, tables.parse("position = centre"))
    assert.same({ color = "darkgray" }, markup.span_attrs("colour = darkgrey"))
    assert.equals("lightgray", markup.color("LightGrey"))
  end)

  it("where an image sits is its float: align, as a paragraph's, says so", function()
    local _, bad = floats.parse("align = centre")
    assert.equals("where an image or a box sits is its float (float = center: left, right, center), not align", bad)
  end)

  it("a width that fills the text is full, an image's as a table's", function()
    assert.same({ width = "100%" }, floats.parse("width = full"))
    assert.same({ width = "100%" }, floats.parse("full"))
  end)

  it("switches are on and off: a style's bold, said off where the style above has it", function()
    assert.equals("bold, italic = off", paras.render_style({ bold = true, italic = false }))
    for _, v in ipairs({ "off", "no", "false" }) do
      assert.same({ bold = false }, paras.parse_style("bold = " .. v))
    end
    local _, bad = paras.parse_style("bold = maybe")
    assert.truthy(bad:find("on or off", 1, true), bad)
  end)
end)

describe("the page's line and a section's", function()
  it("the page's without braces too; a section's braces right after \\newpage, as a LaTeX command's", function()
    local header = markup.header({ "---", "page: A4, landscape", "---" })
    assert.same({ size = "A4", orientation = "landscape" }, header.page.attrs)
    assert.same({ orientation = "landscape" }, markup.section_line("\\newpage{landscape}").attrs)
    assert.same({ orientation = "landscape" }, markup.section_line("\\newpage {landscape}").attrs) -- (a space: read too)
  end)
end)

describe("the language server", function()
  local function hints(lines)
    local buf = H.open(H.copy("rich.docx"))
    neo.config.page = false
    local r = H.row(12)
    api.nvim_buf_set_lines(0, r - 1, r - 1, false, vim.list_extend(vim.deepcopy(lines), { "" }))
    assert(vim.wait(2000, function() return #vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" }) > 0 end))
    local ns = vim.lsp.diagnostic.get_namespace(vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" })[1].id)
    local found = {}
    vim.wait(2000, function()
      found = vim.tbl_map(function(d) return d.message end, vim.diagnostic.get(buf, { namespace = ns }))
      return #found >= #lines
    end)
    table.sort(found)
    return found
  end

  it("hints the tidy form of a value alone: a span's, a section's", function()
    local found = hints({ "Some [words]{red} here.", "\\newpage {landscape}", "" , "More." })
    assert.truthy(vim.tbl_contains(found, "write it as {color = red}"), table.concat(found, "\n"))
    assert.truthy(vim.tbl_contains(found, "write it as \\newpage{orientation = landscape}"), table.concat(found, "\n"))
  end)

  it("hints the page's line in braces", function()
    neo.config.page = true
    local buf = H.open(H.copy("rich.docx"))
    neo.config.page = false
    assert.truthy(H.lines()[2]:match("^page: {"), H.lines()[2])
    api.nvim_buf_set_lines(0, 1, 2, false, { "page: A4, landscape" })
    assert(vim.wait(2000, function() return #vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" }) > 0 end))
    local ns = vim.lsp.diagnostic.get_namespace(vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" })[1].id)
    local found = {}
    vim.wait(2000, function()
      found = vim.tbl_map(function(d) return d.message end, vim.diagnostic.get(buf, { namespace = ns }))
      return #found > 0
    end)
    assert.same({ "write it as page: {size = A4, orientation = landscape}" }, found)
  end)
end)

for _, ext in ipairs({ "docx", "odt" }) do
  describe(ext, function()
    it("values alone, written and read back named", function()
      local path = H.copy("rich." .. ext)
      H.open(path)
      local r = H.row(3)
      api.nvim_buf_set_lines(0, r - 1, r - 1, false, { "{justify, double}" })
      H.replace(4, "Text with", "[Text]{darkred} with")
      H.reopen()
      local lines = H.lines()
      r = H.row(3)
      assert.equals("<=> {line = double}", lines[r - 1])
      assert.truthy(lines[H.row(4)]:find("[Text]{color = darkred} with", 1, true), lines[H.row(4)])
      assert.is_true(require("neoffice.xml").check(zip.read(path, H.MAIN[ext])))
    end)
  end)
end

describe(":Neoffice's switches", function()
  it("take on, off, or nothing (toggles); anything else is said, and changes nothing", function()
    H.open(H.copy("rich.docx"))
    local said, notify = {}, vim.notify
    vim.notify = function(m) said[#said + 1] = m end
    local before = H.doc().tracking
    vim.cmd("Neoffice track of")
    local after_typo = H.doc().tracking
    vim.cmd("Neoffice track on")
    local on = H.doc().tracking
    vim.cmd("Neoffice track")
    local toggled = H.doc().tracking
    vim.cmd("Neoffice comments text maybe")
    vim.notify = notify
    assert.equals(before, after_typo)
    assert.is_true(on)
    assert.is_false(toggled)
    local all = table.concat(said, "\n")
    assert.truthy(all:find(":Neoffice track takes on or off (or nothing, to toggle), not of", 1, true), all)
    assert.truthy(all:find(":Neoffice comments text takes on or off", 1, true), all)
  end)
end)
