-- The document's header and footer, at its top ("header: ...", "footer: <|> Page \page of \pages"):
-- a line of text each, its page number \page, its pages \pages; shown when the document has one;
-- added and edited by their lines, taken away by "header:" with nothing after it (a line deleted:
-- kept as it is); one that is more than a line of text is "⟦kept: a table, 2 images⟧".
local H = dofile("tests/helpers.lua")
local zip = require("neoffice.zip")
local xml = require("neoffice.xml")
local neo = require("neoffice")
local api = vim.api

local function said_by(fn)
  local said, notify = {}, vim.notify
  vim.notify = function(m) said[#said + 1] = m end
  local ok, err = pcall(fn)
  vim.notify = notify
  assert(ok, err)
  return table.concat(said, "\n")
end
local function top(which) -- (its line's text at the top, or nil)
  for _, l in ipairs(H.lines()) do
    local t = l:match("^" .. which .. ": (.*)$")
    if t then
      return t
    end
    if l == "---" and _ > 1 then
      return nil
    end
  end
end
local function set_top(which, text) -- (its line: changed, added after the page's, or deleted)
  local lines = H.lines()
  for r, l in ipairs(lines) do
    if l:match("^" .. which .. ":") then
      api.nvim_buf_set_lines(0, r - 1, r, false, text and { which .. ": " .. text } or {})
      return
    end
  end
  local h = require("neoffice.markup").header(lines)
  api.nvim_buf_set_lines(0, h.page.row, h.page.row, false, { which .. ": " .. text })
end
local function pdf_text(path) -- (what LibreOffice prints of it)
  local dir = vim.fn.tempname()
  vim.fn.mkdir(dir, "p")
  vim.system({ "soffice", "-env:UserInstallation=file://" .. dir .. "/p", "--headless", "--convert-to", "pdf", "--outdir", dir, path }):wait()
  return vim.system({ "pdftotext", "-layout", dir .. "/" .. vim.fn.fnamemodify(path, ":t:r") .. ".pdf", "-" }):wait().stdout or ""
end
local function all_valid(path)
  for name, text in pairs(H.entries(path)) do
    if name:match("%.xml$") or name:match("%.rels$") then
      assert.is_true(xml.check(text), name)
    end
  end
end

for _, ext in ipairs({ "docx", "odt" }) do
  describe(ext .. " header and footer", function()
    local path
    before_each(function()
      neo.config.page = true
      path = H.copy("rich." .. ext)
      H.open(path)
    end)
    after_each(function()
      neo.config.page = false
    end)

    it("aren't shown when the document has none", function()
      assert.is_nil(top("header"))
      assert.is_nil(top("footer"))
    end)

    it("are added, shown, printed by LibreOffice with the page numbers, saved again as they are", function()
      set_top("header", "Short *running* title")
      set_top("footer", "<|> Page \\page of \\pages")
      H.reopen()
      assert.equals("Short *running* title", top("header"))
      assert.equals("<|> Page \\page of \\pages", top("footer"))
      all_valid(path)
      if ext == "docx" then -- (its parts: declared, related, referred to by the section first in it)
        local types, rels, main = zip.read(path, "[Content_Types].xml"), zip.read(path, "word/_rels/document.xml.rels"), zip.read(path, "word/document.xml")
        assert.truthy(types:find('PartName="/word/header1.xml"', 1, true), types)
        assert.truthy(rels:find('relationships/footer" Target="footer1.xml"', 1, true), rels)
        assert.truthy(main:find("<w:sectPr[^>]*><w:headerReference", 1), main:match("<w:sectPr.-</w:sectPr>"))
      else -- (room for them under and over the text: the page layout's header and footer styles)
        local styles = zip.read(path, "styles.xml")
        assert.truthy(styles:find('<style:header%-style><style:header%-footer%-properties[^>]*fo:margin%-bottom="0.5cm"'), styles)
        assert.truthy(styles:find('<style:footer%-style><style:header%-footer%-properties[^>]*fo:margin%-top="0.5cm"'), styles)
      end
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path))
      if H.has_libreoffice then
        local text = pdf_text(path)
        assert.truthy(text:find("Short running title", 1, true), text)
        assert.truthy(text:find("Page 1 of 1", 1, true), text)
      end
    end)

    it("are edited (alignment, bold), and taken away by their line saying nothing", function()
      set_top("header", "Draft")
      set_top("footer", "\\page")
      H.reopen()
      set_top("header", "->> **Draft** two")
      set_top("footer", "<|> \\page")
      H.reopen()
      assert.equals("->> **Draft** two", top("header"))
      assert.equals("<|> \\page", top("footer"))
      set_top("header", nil) -- (its line deleted: kept as it is)
      H.reopen()
      assert.equals("->> **Draft** two", top("header"))
      set_top("header", "")
      H.reopen()
      assert.is_nil(top("header"))
      assert.equals("<|> \\page", top("footer"))
      all_valid(path)
      if H.has_libreoffice then
        local text = pdf_text(path)
        assert.is_nil(text:find("Draft", 1, true), text)
      end
      set_top("footer", "")
      H.reopen()
      assert.is_nil(top("footer"))
      assert.truthy(not H.has_libreoffice or H.libreoffice_reads(path, "Introduction"))
    end)

    it("keep \\\\page as the characters, not the number", function()
      set_top("header", "See \\\\page")
      H.reopen()
      assert.equals("See \\\\page", top("header"))
      if H.has_libreoffice then
        assert.truthy(pdf_text(path):find("See \\page", 1, true))
      end
    end)

    it("aren't a heading or a list: the save says so and changes nothing", function()
      local before = H.bytes(path)
      set_top("header", "# Not a header")
      local said = said_by(H.save)
      assert.truthy(said:find("a header or footer is a line of text", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)

    it("more than a line of text shows as ⟦kept: ...⟧, saying what it has, kept byte for byte; typed over: refused unless it is text", function()
      set_top("header", "One")
      H.reopen()
      -- (a header of two paragraphs, as Word or LibreOffice may make)
      if ext == "docx" then
        local part = zip.read(path, "word/header1.xml")
        zip.write(path, { ["word/header1.xml"] = part:gsub("(<w:p>.-</w:p>)", "%1%1", 1) })
      else
        local styles = zip.read(path, "styles.xml")
        zip.write(path, { ["styles.xml"] = styles:gsub("(<style:header>)(<text:p.-</text:p>)", "%1%2%2", 1) })
      end
      vim.cmd("bwipeout!")
      H.open(path)
      assert.equals("⟦kept: 2 paragraphs⟧", top("header"))
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path))
      -- (its line changed to text: that header now)
      set_top("header", "Now one line")
      H.reopen()
      assert.equals("Now one line", top("header"))
      -- (⟦kept⟧ typed over a header neoffice shows: refused)
      before = H.bytes(path)
      set_top("header", "⟦kept: 2 paragraphs⟧")
      local said = said_by(H.save)
      assert.truthy(said:find("keeps as it is", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)
  end)
end

for _, ext in ipairs({ "docx", "odt" }) do
  describe(ext .. " header and footer, how their text looks", function()
    local path
    before_each(function()
      neo.config.page = true
      path = H.copy("rich." .. ext)
      H.open(path)
    end)
    after_each(function()
      neo.config.page = false
    end)

    it("is written and read back: colour, font, size, highlight, and the page number's", function()
      local line = "<|> [Draft]{color = red} in [small]{font = Arial, size = 8pt}, ==marked==, **Page [\\page]{color = blue}**"
      set_top("header", line)
      H.reopen()
      local markup = require("neoffice.markup") -- (as neoffice writes it: what it says the same)
      assert.same(markup.hf_parse(line), markup.hf_parse(top("header")))
      assert.equals(markup.hf_render(markup.hf_parse(line)), top("header"))
      all_valid(path)
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path))
      if H.has_libreoffice then
        assert.truthy(pdf_text(path):find("Draft in small, marked, Page 1", 1, true))
      end
    end)

    it("can't have a link or a footnote: the save says so, nothing dropped or written", function()
      local before = H.bytes(path)
      set_top("footer", "See [the site](https://example.org)")
      local said = said_by(H.save)
      assert.truthy(said:find("a header or footer can't have a link", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)
  end)
end

for _, ext in ipairs({ "docx", "odt" }) do
  describe(ext .. " a header's image (a logo)", function()
    local path, png
    before_each(function()
      neo.config.page = true
      path = H.copy("rich." .. ext)
      png = vim.fn.fnamemodify(H.FIXTURES .. "dot.png", ":p")
      H.open(path)
    end)
    after_each(function()
      neo.config.page = false
    end)
    local function pdf_images(file) -- (LibreOffice's PDF: each image's horizontal pixels per inch)
      local dir = vim.fn.tempname()
      vim.fn.mkdir(dir, "p")
      vim.system({ "soffice", "-env:UserInstallation=file://" .. dir .. "/p", "--headless", "--convert-to", "pdf", "--outdir", dir, file }):wait()
      local out = {}
      for ppi in (vim.system({ "pdfimages", "-list", dir .. "/" .. vim.fn.fnamemodify(file, ":t:r") .. ".pdf" }):wait().stdout or ""):gmatch("\n%s*1%s+%d+%s+image%s+%d+%s+%d+%s+%S+%s+%d+%s+%d+%s+%S+%s+%S+%s+%d+%s+%d+%s+(%d+)") do
        out[#out + 1] = tonumber(ppi)
      end
      table.sort(out)
      return out
    end

    it("is put in from a file, shown as the document's, its width changed, saved again as it is", function()
      set_top("header", "![logo](" .. png .. "){width = 2cm} Short title")
      H.reopen()
      local shown = top("header")
      local inside = shown:match("^!%[logo%]%((.-)%){width = 2cm} Short title$")
      assert.truthy(inside and inside:match(ext == "docx" and "^word/media/" or "^Pictures/"), shown)
      assert.equals(H.bytes(png), zip.read(path, inside)) -- (the file, in the document)
      all_valid(path)
      if ext == "docx" then -- (related from the header's own relationships)
        local rels = zip.read(path, "word/_rels/header1.xml.rels")
        assert.truthy(rels and rels:find('Target="' .. inside:gsub("^word/", "") .. '"', 1, true), rels)
      else
        assert.truthy(zip.read(path, "META-INF/manifest.xml"):find('manifest:full-path="' .. inside .. '"', 1, true))
      end
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path))
      set_top("header", (shown:gsub("width = 2cm", "width = 3cm")))
      H.reopen()
      assert.equals((shown:gsub("width = 2cm", "width = 3cm")), top("header"))
      if H.has_libreoffice then -- (the logo 3cm wide: its 40 pixels at about 34 per inch; the text's image too)
        local ppi = pdf_images(path)
        assert.truthy(vim.tbl_contains(ppi, 34) or vim.tbl_contains(ppi, 33), vim.inspect(ppi))
        assert.truthy(pdf_text(path):find("Short title", 1, true))
      end
    end)

    it("is only an image in the line: one that floats is refused, and a missing file", function()
      local before = H.bytes(path)
      set_top("header", "![](" .. png .. "){width = 2cm, float = right}")
      local said = said_by(H.save)
      assert.truthy(said:find("image takes only its width", 1, true), said)
      set_top("header", "![](no/such/logo.png) Title")
      said = said_by(H.save)
      assert.truthy(said:find("image not found: no/such/logo.png", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)
  end)
end

describe("docx a footer all in one colour (as official templates have)", function()
  it("shows its text without it, and keeps it on what is typed", function()
    neo.config.page = true
    local path = H.copy("rich.docx")
    H.open(path)
    set_top("footer", "->> [Page \\page of \\pages]{color = #1f4e79}")
    H.reopen()
    assert.equals("->> Page \\page of \\pages", top("footer")) -- (all of it so: the paragraph's, not shown)
    set_top("footer", "->> Page \\page")
    H.reopen()
    assert.equals("->> Page \\page", top("footer"))
    local part = zip.read(path, "word/footer1.xml")
    local _, runs = part:gsub("<w:r>", "")
    local _, colored = part:gsub('<w:color w:val="1F4E79"/>', "")
    assert.equals(runs, colored, part)
    neo.config.page = false
  end)
end)

describe("odt a footer of LibreOffice's page number (in bookmarks, right-aligned)", function()
  it("shows as ->> \\page, and keeps its bookmarks and style when edited", function()
    neo.config.page = true
    local path = H.copy("rich.odt", function(name, text)
      if name ~= "styles.xml" then
        return text
      end
      local style = '<style:style style:name="MP1" style:family="paragraph" style:parent-style-name="Footer"><style:paragraph-properties fo:text-align="end"/></style:style>'
      local footer = '<style:footer><text:p text:style-name="MP1"><text:bookmark-start text:name="PageNumWizard"/><text:page-number text:select-page="current">1</text:page-number><text:bookmark-end text:name="PageNumWizard"/></text:p></style:footer>'
      text = text:gsub("<office:automatic%-styles>", "%0" .. style, 1):gsub("<office:automatic%-styles/>", "<office:automatic-styles>" .. style .. "</office:automatic-styles>", 1)
      return (text:gsub('(<style:master%-page style:name="Standard"[^>]*)/>', "%1>" .. footer .. "</style:master-page>", 1))
    end)
    H.open(path)
    assert.equals("->> \\page", top("footer"))
    set_top("footer", "->> Page \\page")
    H.reopen()
    assert.equals("->> Page \\page", top("footer"))
    local styles = zip.read(path, "styles.xml")
    local footer = styles:match("<style:footer>.-</style:footer>")
    assert.truthy(footer:find('^<style:footer><text:p text:style%-name="MP1"><text:bookmark%-start text:name="PageNumWizard"/>Page <text:page%-number'), footer)
    assert.truthy(footer:find('<text:bookmark%-end text:name="PageNumWizard"/></text:p></style:footer>$'), footer)
    neo.config.page = false
  end)
end)

describe("the header's and footer's lines, as they are typed", function()
  local function complete(row, col)
    local buf = api.nvim_get_current_buf()
    assert(vim.wait(2000, function() return #vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" }) > 0 end))
    local params = { textDocument = { uri = vim.uri_from_bufnr(buf) }, position = { line = row - 1, character = col } }
    local labels = {}
    for _, res in pairs(vim.lsp.buf_request_sync(buf, "textDocument/completion", params, 2000) or {}) do
      for _, item in ipairs(res.result and (res.result.items or res.result) or {}) do
        labels[#labels + 1] = item.label
      end
    end
    return labels
  end
  before_each(function()
    neo.config.page = true
    H.open(H.copy("rich.docx"))
  end)
  after_each(function()
    neo.config.page = false
  end)

  it("are completed: the lines the top hasn't, \\page and \\pages, line numbers on the page's", function()
    api.nvim_buf_set_lines(0, 2, 2, false, { "" })
    local labels = complete(3, 0)
    assert.truthy(vim.tbl_contains(labels, "header") and vim.tbl_contains(labels, "footer"), vim.inspect(labels))
    assert.is_false(vim.tbl_contains(labels, "page"), vim.inspect(labels)) -- (it has that one)
    api.nvim_buf_set_lines(0, 2, 3, false, { "footer: Page \\pa" })
    labels = complete(3, #"footer: Page \\pa")
    assert.same({ "\\page", "\\pages" }, labels)
    local page = H.lines()[2]
    api.nvim_buf_set_lines(0, 1, 2, false, { (page:gsub("}$", ", ")) })
    labels = complete(2, #page + 1)
    assert.truthy(vim.tbl_contains(labels, "line-numbers = on"), vim.inspect(labels))
  end)

  it("say what is wrong with them where they are", function()
    api.nvim_buf_set_lines(0, 2, 2, false, { "header: - a list" })
    local buf = api.nvim_get_current_buf()
    local found
    vim.wait(3000, function()
      for _, d in ipairs(vim.diagnostic.get(buf)) do
        if d.lnum == 2 and d.message:find("a header or footer is a line of text", 1, true) then
          found = true
        end
      end
      return found
    end)
    assert.is_true(found)
  end)
end)

describe("\\page", function()
  before_each(function()
    neo.config.page = true
    H.open(H.copy("rich.docx"))
  end)
  after_each(function()
    neo.config.page = false
  end)

  it("is highlighted in the footer's line, its alignment mark gray", function()
    api.nvim_buf_set_lines(0, 2, 2, false, { "footer: <|> Page \\page of \\pages, not \\\\page" })
    H.reopen()
    local row = vim.fn.index(H.lines(), "footer: <|> Page \\page of \\pages, not \\\\page")
    assert.truthy(row >= 0)
    local found = {}
    for _, m in ipairs(api.nvim_buf_get_extmarks(0, -1, { row, 0 }, { row, -1 }, { details = true })) do
      if m[4].hl_group == "neofficeBreak" or m[4].hl_group == "NeofficeMark" then
        found[#found + 1] = m[4].hl_group .. ":" .. H.lines()[row + 1]:sub(m[3] + 1, m[4].end_col)
      end
    end
    table.sort(found)
    local want = { "NeofficeMark:<|>", "neofficeBreak:\\page", "neofficeBreak:\\pages" }
    if not H.has_yaml then -- (the ":" then neoffice's own gray, not YAML's)
      table.insert(want, 1, "NeofficeMark::")
    end
    assert.same(want, found)
  end)

  it("in the text: written as characters, the language server saying where it is a page number", function()
    local buf = api.nvim_get_current_buf()
    local r = H.row(3)
    api.nvim_buf_set_lines(0, r - 1, r - 1, false, { "Page \\page here, not \\\\page.", "" })
    local found
    vim.wait(3000, function()
      for _, d in ipairs(vim.diagnostic.get(buf)) do
        if d.message:find("only in the header's or footer's line", 1, true) then
          found = (found or 0) + 1
        end
      end
      return found ~= nil
    end)
    assert.equals(1, found) -- (once: not for \\page)
    H.reopen() -- (both the characters)
    assert.truthy(vim.tbl_contains(H.lines(), "Page \\page here, not \\page."), table.concat(H.lines(), "\n"))
  end)
end)

describe("the top's highlighting, whatever a header's or footer's line says", function()
  before_each(function()
    neo.config.page, neo.config.styles = true, true
  end)
  after_each(function()
    neo.config.page, neo.config.styles = false, false
  end)

  it("isn't spoilt by what YAML would read as an error (⟦kept: ...⟧, **bold**, [words]{...})", function()
    H.open(H.copy("rich.docx"))
    local buf = api.nvim_get_current_buf()
    api.nvim_buf_set_lines(0, 2, 2, false, { "header: ⟦kept: 2 images⟧", "footer: **Draft** [x]{color = red} \\page" })
    api.nvim_exec_autocmds("TextChanged", { buffer = buf }) -- (as typed: decorated again)
    -- (no YAML tree-sitter over the top as one document: neoffice's, line by line)
    vim.treesitter.get_parser(buf):parse(true)
    assert.is_nil(vim.treesitter.get_parser(buf):children().yaml)
    local function groups(row)
      local out = {}
      for _, m in ipairs(api.nvim_buf_get_extmarks(buf, -1, { row, 0 }, { row, -1 }, { details = true })) do
        if m[4].hl_group then
          out[#out + 1] = m[4].hl_group .. ":" .. H.lines()[row + 1]:sub(m[3] + 1, m[4].end_col)
        end
      end
      return table.concat(out, " ")
    end
    local lines = H.lines()
    local kept = vim.fn.index(lines, "header: ⟦kept: 2 images⟧")
    assert.truthy(kept >= 0, table.concat(lines, "\n"))
    -- (a line it doesn't show, but keeps: it says so)
    assert.truthy(groups(kept):find("NeofficeMark:⟦kept: 2 images⟧", 1, true), groups(kept))
    local footer = vim.fn.index(lines, "footer: **Draft** [x]{color = red} \\page")
    assert.truthy(groups(footer):find((H.has_yaml and "@string.yaml" or "Normal") .. ":**Draft** [x]{color = red} \\page", 1, true), groups(footer))
    assert.truthy(groups(footer):find("neofficeBreak:\\page", 1, true), groups(footer))
    -- (the styles after them: highlighted as before, their names as YAML's keys)
    local style = vim.fn.index(lines, "styles:") + 1
    assert.truthy(groups(style):find("Normal", 1, true), groups(style))
  end)
end)

describe("a footer whose XML is indented (as pandoc writes .odt files)", function()
  if not H.has_pandoc then
    return
  end
  it("is read as ODF reads it: its whitespace one space, none at its ends; saved unchanged as it was", function()
    local dir = vim.fn.tempname()
    vim.fn.mkdir(dir, "p")
    vim.fn.writefile({ "First paragraph." }, dir .. "/in.md")
    assert(vim.system({ "pandoc", dir .. "/in.md", "-o", dir .. "/doc.odt" }):wait().code == 0)
    assert.truthy(zip.read(dir .. "/doc.odt", "styles.xml"):find("<text:page%-number[^>]*>%s*\n"), "pandoc's footer: indented") -- (what this is about)
    neo.config.page = true
    local ok, err = pcall(function()
      H.open(dir .. "/doc.odt")
      assert.truthy(vim.tbl_contains(H.lines(), "footer: <|> \\page"), table.concat(H.lines(), "\n"))
      local before = H.bytes(dir .. "/doc.odt")
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(dir .. "/doc.odt"))
    end)
    neo.config.page = false
    assert(ok, err)
  end)
end)
