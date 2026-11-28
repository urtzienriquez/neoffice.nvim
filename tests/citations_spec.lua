-- Citations from .bib files (cite.lua): "[@key]" in the buffer, as in R Markdown; in the file a
-- Zotero citation (Word's field, LibreOffice's reference mark) showing the text pandoc's citeproc
-- formats in the document's style, all its citations together, and its bibliography.
local H = dofile("tests/helpers.lua")
local zip = require("neoffice.zip")
local cite = require("neoffice.cite")
local markup = require("neoffice.markup")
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

describe("a citation's syntax", function()
  it("is pandoc's: items, prefixes, locators, the author left out; not an address, a link or words in brackets", function()
    assert.same({ { key = "doe2019", prefix = "see", suffix = ", p. 3" }, { key = "roe2018", prefix = "", suffix = "", suppress = true } },
      cite.parse("see @doe2019, p. 3; -@roe2018"))
    assert.equals("[see @doe2019, p. 3; -@roe2018]", cite.render(cite.parse("see @doe2019, p. 3; -@roe2018")))
    assert.equals("smith2020a", cite.parse("@smith2020a.")[1].key) -- (punctuation after it: not its)
    assert.is_nil(cite.parse("x@y.org"))
    assert.is_nil(cite.parse("see above"))
    for _, line in ipairs({ "mail [x@y.org]", "a [link](http://x)", "[mail @me](http://x)", "[w]{color = red}", "[@x]{color = red}", "\\[@a\\]", "bare @smith2020a" }) do
      local _, chars = markup.parse(line)
      for _, c in ipairs(chars) do
        assert.is_nil(c.cite, line)
      end
    end
  end)

  it("in text, \"[@x]\" written as characters stays so (escaped)", function()
    assert.equals("A \\[@x\\] b", markup.render({ { text = "A [@x] b" } }, {}))
  end)
end)

if not H.has_pandoc then
  describe("citations", function() pending("need pandoc") end)
  return
end

for _, ext in ipairs({ "docx", "odt" }) do
  describe(ext .. " citations", function()
    local path
    before_each(function()
      path = H.copy("rich." .. ext)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib") -- (beside it: found)
      neo.config.citations = { style = "apa" }
      H.open(path)
    end)
    after_each(function()
      neo.config.citations = nil
    end)
    local function main()
      return zip.read(path, H.MAIN[ext])
    end
    local function codes() -- (the citations' JSON, in order)
      local out = {}
      local text = main():gsub("&quot;", '"'):gsub("&amp;", "&")
      local pattern = ext == "odt" and 'reference%-mark%-start text:name="ZOTERO_ITEM CSL_CITATION (%b{})' or "ZOTERO_ITEM CSL_CITATION (%b{})" -- (once each: not its end's)
      for json in text:gmatch(pattern) do
        out[#out + 1] = vim.json.decode(json)
      end
      return out
    end
    local function type_them()
      H.set(12, "Last [@smith2020a] and [see @doe2019, p. 3; @smith2020b].")
      local n = api.nvim_buf_line_count(0)
      api.nvim_buf_set_lines(0, n, n, false, { "", "\\bibliography" })
    end

    it("are written as Zotero's, formatted all together, the bibliography too; read back as typed", function()
      type_them()
      local said = said_by(H.reopen)
      assert.is_nil(said:find("failed", 1, true), said)
      assert.truthy(vim.tbl_contains(H.lines(), "Last [@smith2020a] and [see @doe2019, p. 3; @smith2020b]."), table.concat(H.lines(), "\n"))
      assert.truthy(vim.tbl_contains(H.lines(), "\\bibliography"))
      local c = codes()
      assert.equals(2, #c)
      assert.equals("smith2020a", c[1].citationItems[1].itemData["citation-key"])
      assert.equals("Lizards in the sun", c[1].citationItems[1].itemData.title) -- (its data, from the .bib)
      assert.same({ "see", "3", "page" }, { c[2].citationItems[1].prefix, c[2].citationItems[1].locator, c[2].citationItems[1].label })
      assert.equals("(Smith, 2020b)", c[1].properties.plainCitation) -- ("b": both are of 2020, all formatted together)
      assert.equals("(see Doe & Roe, 2019, p. 3; Smith, 2020a)", c[2].properties.plainCitation)
      local text = main()
      assert.truthy(text:find("(Smith, 2020b)", 1, true), "its text")
      assert.truthy(text:find("Lizards in the shade", 1, true), "the bibliography's entries")
      if ext == "docx" then
        assert.truthy(text:find("ADDIN ZOTERO_BIBL", 1, true))
        assert.truthy((zip.read(path, "docProps/custom.xml") or ""):find('name="ZOTERO_PREF_1"', 1, true))
        assert.truthy(zip.read(path, "_rels/.rels"):find("custom-properties", 1, true))
      else
        assert.truthy(text:find('<text:section text:name="ZOTERO_BIBL', 1, true))
        assert.truthy((zip.read(path, "meta.xml") or ""):find('meta:name="ZOTERO_PREF_1"', 1, true))
      end
      for name, t in pairs(H.entries(path)) do
        if name:match("%.xml$") or name:match("%.rels$") then
          assert.is_true(require("neoffice.xml").check(t), name)
        end
      end
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path)) -- (unchanged: not formatted again)
    end)

    it("keep their text when the paragraph is edited; deleting one formats the others again", function()
      type_them()
      H.save()
      local id = codes()[1].citationID
      local format, calls = cite.format, 0
      cite.format = function(...) calls = calls + 1 return format(...) end
      H.replace(12, "Last", "Final")
      local ok, err = pcall(H.save)
      cite.format = format
      assert(ok, err)
      assert.truthy(main():find(">%(Smith, 2020b%)<"), "its text as formatted, not […]")
      assert.equals(id, codes()[1].citationID) -- (the same citation: not written again)
      assert.equals(0, calls) -- (none changed: not formatted again)
      H.replace(12, " [@smith2020a]", "")
      H.reopen()
      local c = codes()
      assert.equals(1, #c)
      assert.equals("(see Doe & Roe, 2019, p. 3; Smith, 2020)", c[1].properties.plainCitation) -- (no "a" now)
    end)

    it("in a numbered style: numbers in order of citation, the bibliography numbered", function()
      neo.config.citations = { style = "nature" }
      if not cite.style_file("nature") then
        return pending("needs Zotero's nature.csl")
      end
      type_them()
      H.reopen()
      local c = codes()
      assert.equals("1", c[1].properties.plainCitation)
      assert.equals("see 2,3", c[2].properties.plainCitation)
      if ext == "docx" then
        assert.truthy(main():find('<w:vertAlign w:val="superscript"/>', 1, true))
      end
    end)

    it("of a key the .bib files haven't: the save says so and changes nothing", function()
      local before = H.bytes(path)
      H.set(12, "Last [@nobody2000].")
      local said = said_by(H.save)
      assert.truthy(said:find("@nobody2000 isn't an entry of the .bib files", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)

    it("taken from the document's Zotero preferences: its style", function()
      type_them()
      H.reopen() -- (APA, written in its preferences)
      neo.config.citations = { style = "nature" } -- (setup()'s: the document's say otherwise)
      H.replace(12, " [@smith2020a]", "")
      H.reopen()
      assert.equals("(see Doe & Roe, 2019, p. 3; Smith, 2020)", codes()[1].properties.plainCitation)
    end)

    it("of Zotero's, matched to the .bib by DOI; one that isn't kept as it is, formatted with the others", function()
      type_them()
      H.save()
      -- (two of Zotero's added in the file: one of an item the .bib has, by its DOI; one it hasn't)
      local zotero = function(data, text)
        local json = vim.json.encode({ citationID = "zot" .. data.title:sub(1, 3), properties = { formattedCitation = text, plainCitation = text, noteIndex = 0 },
          citationItems = { { id = 99, uris = { "http://zotero.org/users/1/items/ABCD" }, itemData = data } }, schema = cite.SCHEMA })
        if ext == "docx" then
          return '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">ADDIN ZOTERO_ITEM CSL_CITATION '
            .. json:gsub("&", "&amp;"):gsub("<", "&lt;") .. '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>' .. text .. '</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        end
        local name = ("ZOTERO_ITEM CSL_CITATION " .. json .. " RNDabc"):gsub("&", "&amp;"):gsub('"', "&quot;"):gsub("<", "&lt;")
        return '<text:reference-mark-start text:name="' .. name .. '"/>' .. text .. '<text:reference-mark-end text:name="' .. name .. '"/>'
      end
      local known = zotero({ type = "article-journal", title = "Snakes by night", DOI = "10.1000/XYZ123", author = { { family = "Roe", given = "Jane" } }, issued = { ["date-parts"] = { { 2018 } } } }, "(Roe 2018)")
      local unknown = zotero({ type = "book", title = "Frogs", author = { { family = "Kim", given = "Lee" } }, issued = { ["date-parts"] = { { 2001 } } } }, "(Kim 2001)")
      local text = main() -- (in a paragraph of their own, at the end)
      if ext == "docx" then
        text = text:gsub("(<w:sectPr)", function(s) return "<w:p><w:r><w:t>Zotero's </w:t></w:r>" .. known .. unknown .. "</w:p>" .. s end, 1)
      else
        text = text:gsub("(</office:text>)", function(s) return "<text:p>Zotero's " .. known .. unknown .. "</text:p>" .. s end, 1)
      end
      zip.write(path, { [H.MAIN[ext]] = text })
      vim.cmd("bwipeout!")
      H.open(path)
      local shown = table.concat(H.lines(), "\n")
      assert.truthy(shown:find("[@roe2018]", 1, true), shown) -- (by its DOI)
      assert.truthy(shown:find("⟦(Kim 2001)⟧", 1, true), shown) -- (not in the .bib: kept)
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path)) -- (nothing changed: none formatted again)
      H.replace(12, "Last", "Last [@roe2018]") -- (a citation added: all formatted again, Zotero's own by its data)
      H.save()
      local plain = vim.tbl_map(function(c) return c.properties.plainCitation end, codes())
      assert.truthy(vim.tbl_contains(plain, "(Kim, 2001)"), vim.inspect(plain))
      local kept = vim.iter(codes()):find(function(c) return c.citationID == "zotFro" end)
      assert.same({ "http://zotero.org/users/1/items/ABCD" }, kept.citationItems[1].uris) -- (its link to the library, kept)
    end)

    if H.has_libreoffice then
      it("show as formatted in LibreOffice", function()
        type_them()
        H.save()
        local dir = vim.fn.tempname()
        vim.fn.mkdir(dir, "p")
        vim.system({ "soffice", "-env:UserInstallation=file://" .. dir .. "/p", "--headless", "--convert-to", "pdf", "--outdir", dir, path }):wait()
        local text = (vim.system({ "pdftotext", "-layout", dir .. "/" .. vim.fn.fnamemodify(path, ":t:r") .. ".pdf", "-" }):wait().stdout or ""):gsub("%s+", " ")
        assert.truthy(text:find("Last (Smith, 2020b) and (see Doe & Roe, 2019, p. 3; Smith, 2020a).", 1, true), text)
        assert.truthy(text:find("Smith, A. (2020a). Lizards in the shade. Oikos.", 1, true), text)
      end)
    end
  end)
end

describe("a citation moved with its paragraph (dd, p)", function()
  if not H.has_pandoc then
    return
  end
  for _, ext in ipairs({ "docx", "odt" }) do
    it(ext .. ": still shows its formatted text", function()
      local path = H.copy("rich." .. ext)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
      neo.config.citations = { style = "apa" }
      H.open(path)
      H.set(12, "Moved [@roe2018].")
      H.reopen()
      local r = H.row(12)
      local line = H.lines()[r]
      api.nvim_buf_set_lines(0, r - 1, r + 1, false, {}) -- (cut, and put back at the end)
      local n = api.nvim_buf_line_count(0)
      api.nvim_buf_set_lines(0, n, n, false, { "", line })
      H.reopen()
      neo.config.citations = nil
      assert.truthy(zip.read(path, H.MAIN[ext]):find(">%(Roe, 2018%)<"), "formatted, not […]")
    end)
  end
end)
