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
    local line = markup.render({ { text = "A [@x]{.full} b" } }, {})
    assert.equals("A \\[@x]{.full} b", line)
    local _, chars = markup.parse(line) -- (read back: those characters)
    assert.equals("A [@x]{.full} b", table.concat(vim.tbl_map(function(ch) return ch.ch or "" end, chars)))
    assert.is_nil(vim.iter(chars):find(function(ch) return ch.cite end))
  end)

  it("[@key]{.full}: the reference in full; only that word after it", function()
    local _, chars = markup.parse("Mine: [@doe2019; @roe2018]{.full} done")
    local c = vim.iter(chars):find(function(ch) return ch.cite end)
    assert.is_true(c.cite.full)
    assert.same({ "doe2019", "roe2018" }, vim.tbl_map(function(it) return it.key end, c.cite.items))
    assert.equals("[@doe2019; @roe2018]{.full}", cite.render(c.cite.items, c.cite.full))
    assert.equals(" done", table.concat(vim.tbl_map(function(ch) return ch.ch or "" end, vim.list_slice(chars, #chars - 4))))
    for _, line in ipairs({ "[@x]{.fully}", "[@x]{full}", "[@x]{.full", "\\[@x\\]{.full}" }) do
      local _, cs = markup.parse(line)
      for _, ch in ipairs(cs) do
        assert.is_nil(ch.cite, line)
      end
    end
    assert.equals("a reference in full is written [@key]{.full}", select(2, markup.span_attrs("full")))
    local _, cs = markup.parse("[@x] {.full}") -- (a space between: a citation, then text)
    local cc = vim.iter(cs):find(function(ch) return ch.cite end)
    assert.is_nil(cc.cite.full)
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
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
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
      neo.config.citations = { style = "neoffice-test-numbers", styles = H.FIXTURES }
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
      H.reopen() -- (author-date, written in its preferences)
      neo.config.citations = { style = "neoffice-test-numbers", styles = H.FIXTURES } -- (setup()'s: the document's say otherwise)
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

    local function fulls() -- (the references in full's JSON, in order: neoffice's code)
      local out = {}
      local text = main():gsub("&quot;", '"'):gsub("&amp;", "&")
      local pattern = ext == "odt" and 'reference%-mark%-start text:name="NEOFFICE_FULLCITE CSL_CITATION (%b{})' or "ADDIN NEOFFICE_FULLCITE CSL_CITATION (%b{})"
      for json in text:gmatch(pattern) do
        out[#out + 1] = vim.json.decode(json)
      end
      return out
    end

    it("in full ([@key]{.full}): the bibliography's entry in place, not in the bibliography, not counted", function()
      neo.config.citations = { style = "neoffice-test-numbers", styles = H.FIXTURES }
      H.set(12, "In this publication: [see @roe2018]{.full}")
      local n = api.nvim_buf_line_count(0)
      api.nvim_buf_set_lines(0, n, n, false, { "", "Others [@smith2020a; @doe2019].", "", "\\bibliography" })
      local said = said_by(H.reopen)
      assert.is_nil(said:find("failed", 1, true), said)
      local shown = H.lines()
      assert.truthy(vim.tbl_contains(shown, "In this publication: [see @roe2018]{.full}"), table.concat(shown, "\n"))
      assert.truthy(vim.tbl_contains(shown, "Others [@smith2020a; @doe2019]."), table.concat(shown, "\n"))
      local f = fulls()
      assert.equals(1, #f)
      assert.equals("Snakes at night", f[1].citationItems[1].itemData.title)
      local entry = f[1].properties.plainCitation
      assert.truthy(entry:find("^see Roe, J%. Snakes at night%. ") and entry:find("Copeia", 1, true), entry) -- (no "1." before it, no tab)
      assert.equals("1,2", codes()[1].plainCitation or codes()[1].properties.plainCitation) -- (the others: numbered from 1, it isn't one)
      assert.equals(1, #codes()) -- (not one of Zotero's: its plugins leave it as it is)
      local text = main():gsub("<w:instrText[^>]*>.-</w:instrText>", ""):gsub('text:name="[^"]*"', "") -- (what shows: not the codes)
      local _, times = text:gsub("Snakes at night", "")
      assert.equals(1, times) -- (in place only, not in the bibliography)
      assert.truthy(text:find("Lizards in the sun", 1, true)) -- (the others: in it)
      local before = H.bytes(path)
      vim.bo.modified = true
      H.save()
      assert.equals(before, H.bytes(path)) -- (unchanged: not formatted again)
      local r = H.row(12) -- (a citation again: now in the bibliography; "{.full}" deleted where it is, the line not retyped)
      local line = H.lines()[r]
      local at = line:find("{.full}", 1, true)
      api.nvim_buf_set_text(0, r - 1, at - 1, r - 1, at + 6, {})
      H.reopen()
      assert.equals(0, #fulls())
      assert.equals(2, #codes())
      assert.equals("see 1", codes()[1].properties.plainCitation)
      assert.truthy(vim.tbl_contains(H.lines(), "In this publication: [see @roe2018]"))
      r = H.row(12) -- (and typed right after it: in full again)
      line = H.lines()[r]
      api.nvim_buf_set_text(0, r - 1, #line, r - 1, #line, { "{.full}" })
      H.reopen()
      assert.equals(1, #fulls())
      assert.equals(1, #codes())
    end)

    it("in full, in an author-date style; with words before and after it, two of them", function()
      H.set(12, "Read [see @smith2020b; @doe2019, ch. 2]{.full}")
      H.save()
      local format, calls = cite.format, 0 -- (saved again, not reopened: as written, not written again)
      cite.format = function(...) calls = calls + 1 return format(...) end
      H.replace(12, "Read ", "Reading ") -- (its paragraph edited: the citation looked at again)
      local ok, err = pcall(H.save)
      cite.format = format
      assert(ok, err)
      assert.equals(0, calls)
      H.reopen()
      assert.truthy(vim.tbl_contains(H.lines(), "Reading [see @smith2020b; @doe2019, chap. 2]{.full}"), table.concat(H.lines(), "\n"))
      local entry = fulls()[1].properties.plainCitation
      assert.equals("see Smith, A. (2020). Lizards in the shade. Oikos.; Doe, J., & Roe, J. (2019). Vipera biology. Press., chap. 2", entry)
      if ext == "docx" then -- (its italics: the bibliography's)
        assert.truthy(main():find('<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Vipera biology</w:t></w:r>', 1, true)) -- (the style's: the book's title)
      end
    end)

    -- (a Zotero citation of the file: as a collaborator's Zotero wrote it, its link to their library)
    local function zotero_field(data, text, id)
      local json = vim.json.encode({ citationID = id, properties = { formattedCitation = text, plainCitation = text, noteIndex = 0 },
        citationItems = { { id = 7, uris = { "http://zotero.org/users/1/items/" .. id }, itemData = data } }, schema = cite.SCHEMA })
      if ext == "docx" then
        return '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">ADDIN ZOTERO_ITEM CSL_CITATION '
          .. json:gsub("&", "&amp;"):gsub("<", "&lt;") .. '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>' .. text .. '</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
      end
      local name = ("ZOTERO_ITEM CSL_CITATION " .. json .. " RNDabc"):gsub("&", "&amp;"):gsub('"', "&quot;"):gsub("<", "&lt;")
      return '<text:reference-mark-start text:name="' .. name .. '"/>' .. text .. '<text:reference-mark-end text:name="' .. name .. '"/>'
    end
    local DOE = { type = "book", title = "Vipera biology", ["citation-key"] = "doe2019", author = { { family = "Doe", given = "John" } }, issued = { ["date-parts"] = { { 2019 } } } }
    local function with_paragraph(inner) -- (a paragraph at the end of the file, written as given)
      local text = main()
      if ext == "docx" then
        text = text:gsub("(<w:sectPr)", function(x) return "<w:p>" .. inner .. "</w:p>" .. x end, 1)
      else
        text = text:gsub("(</office:text>)", function(x) return "<text:p>" .. inner .. "</text:p>" .. x end, 1)
      end
      zip.write(path, { [H.MAIN[ext]] = text })
      vim.cmd("bwipeout!")
      H.open(path)
    end

    it("of the file, in a paragraph edited after it is opened: kept as they are (their id, Zotero's links), not formatted again", function()
      with_paragraph((ext == "docx" and '<w:r><w:t xml:space="preserve">Reviewed text </w:t></w:r>' or "Reviewed text ")
        .. zotero_field(DOE, "(Doe, 2019)", "zotDoe") .. (ext == "docx" and '<w:r><w:t xml:space="preserve"> end.</w:t></w:r>' or " end."))
      local n = #H.paras()
      assert.equals("Reviewed text [@doe2019] end.", H.paras()[n])
      local format, calls = cite.format, 0
      cite.format = function(...) calls = calls + 1 return format(...) end
      H.replace(n, "Reviewed", "Revised")
      local ok, err = pcall(H.save)
      cite.format = format
      assert(ok, err)
      assert.equals(0, calls)
      local c = codes()[1]
      assert.equals("zotDoe", c.citationID)
      assert.same({ "http://zotero.org/users/1/items/zotDoe" }, c.citationItems[1].uris)
      assert.truthy(main():find(">(Doe, 2019)<", 1, true), "its text, as it was")
    end)

    it("typed with tracking on: in the tracked insertion, gone with it when rejected", function()
      vim.cmd("Neoffice track on")
      local r = H.row(12)
      local line = H.lines()[r]
      api.nvim_buf_set_text(0, r - 1, #line - 1, r - 1, #line - 1, { " [@doe2019] typed" })
      require("neoffice.changes").after_edit(api.nvim_get_current_buf())
      H.save()
      if ext == "docx" then -- (the field's runs in the w:ins of the text around it)
        assert.truthy(main():find('<w:ins [^>]*><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/>.-<w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> typed</w:t></w:r></w:ins>'))
      end
      H.reopen()
      assert.equals("Last paragraph [@doe2019] typed.", H.paras()[12])
      require("neoffice.changes").resolve("reject", true)
      assert.equals("Last paragraph.", H.paras()[12])
      H.reopen()
      assert.equals(0, #codes())
    end)

    if ext == "docx" then
      for _, known in ipairs({ true, false }) do
        it("in a collaborator's tracked insertion" .. (known and "" or ", of an item the .bib hasn't (a field)") .. ": in it still when the paragraph is edited", function()
          if not known then
            os.remove(vim.fs.dirname(path) .. "/refs.bib")
          end
          with_paragraph('<w:r><w:t xml:space="preserve">Reviewed text</w:t></w:r><w:ins w:id="77" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve"> as shown </w:t></w:r>'
            .. zotero_field(DOE, "(Doe, 2019)", "zotDoe") .. '<w:r><w:t xml:space="preserve"> more</w:t></w:r></w:ins><w:r><w:t xml:space="preserve"> end.</w:t></w:r>')
          local n = #H.paras()
          H.replace(n, "Reviewed", "Revised")
          H.save()
          assert.truthy(main():find('<w:ins w:id="77" w:author="Reviewer" [^>]*><w:r><w:t xml:space="preserve"> as shown </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/>.-<w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> more</w:t></w:r></w:ins>'))
          H.reopen()
          assert.equals(1, #vim.tbl_filter(function(ch) return ch.author == "Reviewer" end, vim.tbl_values(H.doc().change)))
          require("neoffice.changes").resolve("reject", true)
          assert.equals("Revised text end.", H.paras()[#H.paras()]) -- (rejected: the citation goes with its text)
        end)
      end
    end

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

describe("citations in a document pandoc made (as manuscript.nvim's exports)", function()
  if not H.has_pandoc then
    return
  end
  for _, ext in ipairs({ "docx", "odt" }) do
    local function made(csl) -- (with pandoc, its "csl" property saying csl; the .bib beside it)
      local dir = vim.fn.tempname()
      vim.fn.mkdir(dir, "p")
      vim.fn.writefile({ "---", "csl: " .. csl, "---", "", "First paragraph.", "", "Second paragraph." }, dir .. "/in.md")
      assert(vim.system({ "pandoc", dir .. "/in.md", "-o", dir .. "/doc." .. ext }):wait().code == 0)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", dir .. "/refs.bib")
      return dir .. "/doc." .. ext, dir
    end
    local function plain_of(path) -- (the citations' texts, as written)
      local out = {}
      local text = zip.read(path, H.MAIN[ext]):gsub("&quot;", '"'):gsub("&amp;", "&")
      for json in text:gmatch(ext == "odt" and 'reference%-mark%-start text:name="ZOTERO_ITEM CSL_CITATION (%b{})' or "ZOTERO_ITEM CSL_CITATION (%b{})") do
        out[#out + 1] = vim.json.decode(json).properties.plainCitation
      end
      return out
    end
    after_each(function()
      neo.config.citations = nil
    end)

    it(ext .. ": formatted in the style it says, the .csl beside it first; still so when opened again", function()
      local path, dir = made("journal.csl")
      vim.uv.fs_copyfile(H.FIXTURES .. "neoffice-test-numbers.csl", dir .. "/journal.csl")
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES } -- (setup()'s: not this document's)
      H.open(path)
      H.set(1, "First paragraph [@doe2019].")
      H.reopen()
      assert.same({ "1" }, plain_of(path))
      local id = (ext == "docx" and zip.read(path, "docProps/custom.xml") or zip.read(path, "meta.xml")):gsub("&quot;", '"'):match('style id="([^"]+)"')
      assert.equals("http://www.zotero.org/styles/neoffice-test-numbers", id) -- (Zotero's preferences: the style's own id)
      neo.config.citations = {} -- (the style its preferences name not found: the next, the file beside it)
      H.set(2, "Second paragraph [@smith2020a].")
      H.reopen()
      assert.same({ "1", "2" }, plain_of(path))
      H.set(2, "Second paragraph.")
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
      os.remove(dir .. "/journal.csl") -- (opened again, elsewhere: by its id, as found)
      H.set(2, "Second paragraph [@roe2018].")
      H.reopen()
      assert.same({ "1", "2" }, plain_of(path))
    end)

    it(ext .. ": a style it names but isn't found: said, and formatted in pandoc's", function()
      local path = made("nowhere-to-be-found.csl")
      neo.config.citations = { styles = H.FIXTURES }
      H.open(path)
      H.set(1, "First paragraph [@doe2019].")
      local said = said_by(H.reopen)
      assert.truthy(said:find("the citation style nowhere-to-be-found isn't in Zotero's styles folder", 1, true), said)
      assert.same({ "(Doe and Roe 2019)" }, plain_of(path))
    end)
  end
end)

describe("the citations' styles", function()
  if not H.has_pandoc then
    return
  end
  local refs = { doe2019 = { type = "book", title = "Vipera biology", author = { { family = "Doe", given = "John" } }, issued = { ["date-parts"] = { { 2019 } } }, publisher = "Press" } }

  it("neoffice's own: each formats a citation and a bibliography (none puts them in footnotes)", function()
    local files = vim.fn.glob(cite.BUNDLED .. "/*.csl", true, true)
    assert.equals(12, #files)
    for _, file in ipairs(files) do
      local out = cite.format({ { items = { { key = "doe2019", prefix = "", suffix = "" } } } }, refs, file, true)
      assert.truthy(cite.plain(out.texts[1]):find("[%w]"), file)
      assert.truthy(cite.plain(out.bibliography[1]):find("Vipera", 1, true), file)
      local name = vim.fs.basename(file):gsub("%.csl$", "")
      assert.truthy(vim.fn.readfile(file, "", 40)[1]:find("<?xml", 1, true), file)
      assert.truthy(table.concat(vim.fn.readfile(file), "\n"):find("creativecommons.org/licenses/by%-sa/3%.0"), file) -- (its license, in it)
      assert.equals(name, cite.style_name("http://www.zotero.org/styles/" .. name))
    end
  end)

  it("found yours first (setup()'s folders, one or several), then Zotero's, then neoffice's", function()
    local mine = vim.fn.tempname()
    vim.fn.mkdir(mine, "p")
    vim.uv.fs_copyfile(H.FIXTURES .. "neoffice-test-numbers.csl", mine .. "/apa.csl")
    neo.config.citations = { styles = { vim.fn.tempname(), mine } }
    assert.equals(mine .. "/apa.csl", cite.style_file("apa")) -- (yours, of that name: over neoffice's)
    assert.equals(cite.BUNDLED .. "/nature.csl", cite.style_file("http://www.zotero.org/styles/nature"):gsub("^.*/styles/", cite.BUNDLED .. "/")) -- (by Zotero's id)
    local outside = vim.fn.tempname() -- (a style beside the folder: never by a name like a path, "../x/y")
    vim.fn.mkdir(outside, "p")
    vim.uv.fs_copyfile(H.FIXTURES .. "neoffice-test-numbers.csl", outside .. "/sneaky.csl")
    assert.is_nil(cite.style_file("../" .. vim.fs.basename(outside) .. "/sneaky"))
    assert.truthy(vim.tbl_contains(cite.style_names(), "ieee"))
    neo.config.citations = nil
    local home = vim.env.HOME -- (no Zotero: neoffice's own)
    vim.env.HOME = vim.fn.tempname()
    local ok, err = pcall(function()
      assert.equals(cite.BUNDLED .. "/nature.csl", cite.style_file("nature"))
      assert.equals(cite.BUNDLED .. "/global-ecology-and-biogeography.csl", cite.style_file("http://www.zotero.org/styles/global-ecology-and-biogeography"))
    end)
    vim.env.HOME = home
    assert(ok, err)
  end)

  it("Zotero's preferences with another style: the rest of them as they were", function()
    local old = '<data data-version="3" zotero-version="6.0"><session id="ab12"/><style id="http://www.zotero.org/styles/apa" locale="de-DE" hasBibliography="1"/><prefs><pref name="fieldType" value="Field"/><pref name="noteType" value="0"/></prefs></data>'
    local new = cite.prefs_with_style(old, "nature", "Field")
    assert.equals(old:gsub("styles/apa", "styles/nature"), new)
  end)

  for _, ext in ipairs({ "docx", "odt" }) do
    describe(ext .. ", at the top (citations: apa)", function()
      local path
      before_each(function()
        neo.config.page = true
        path = H.copy("rich." .. ext)
        vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
        H.open(path)
      end)
      after_each(function()
        neo.config.page, neo.config.citations = false, nil
      end)
      local function plain()
        local text = zip.read(path, H.MAIN[ext]):gsub("&quot;", '"'):gsub("&amp;", "&")
        local json = text:match(ext == "odt" and 'reference%-mark%-start text:name="ZOTERO_ITEM CSL_CITATION (%b{})' or "ZOTERO_ITEM CSL_CITATION (%b{})")
        return json and vim.json.decode(json).properties.plainCitation
      end
      local function top(name)
        return vim.fn.index(H.lines(), name) + 1
      end

      it("shows the style they are in; another typed: formatted in it, the document's from then on", function()
        assert.equals(0, top("citations: chicago-author-date")) -- (no citations, no style named: not shown)
        local r = vim.fn.index(H.lines(), "Last paragraph.") + 1
        api.nvim_buf_set_lines(0, r - 1, r, false, { "Last paragraph [@doe2019]." })
        H.reopen()
        assert.truthy(top("citations: chicago-author-date") > 0, table.concat(H.lines(), "\n")) -- (pandoc's, as none is named)
        assert.equals("(Doe and Roe 2019)", plain())
        api.nvim_buf_set_lines(0, top("citations: chicago-author-date") - 1, top("citations: chicago-author-date"), false, { "citations: nature" })
        H.reopen()
        assert.truthy(top("citations: nature") > 0, table.concat(H.lines(), "\n"))
        assert.equals("1", plain())
        local hl = {} -- (its name as the header's)
        for _, m in ipairs(api.nvim_buf_get_extmarks(0, -1, { top("citations: nature") - 1, 0 }, { top("citations: nature") - 1, 9 }, { details = true })) do
          hl[#hl + 1] = m[4].hl_group
        end
        assert.truthy(vim.tbl_contains(hl, H.has_yaml and "@property.yaml" or "NeofficeStyleName"), vim.inspect(hl))
        api.nvim_buf_set_lines(0, top("citations: nature") - 1, top("citations: nature"), false, { "citations: chicago-author-date" })
        H.save() -- (back, without opening it again: as it says, not as it was when opened)
        assert.equals("(Doe and Roe 2019)", plain())
        api.nvim_buf_set_lines(0, top("citations: chicago-author-date") - 1, top("citations: chicago-author-date"), false, { "citations: nature" })
        H.save()
        assert.equals("1", plain())
        local prefs = (ext == "docx" and zip.read(path, "docProps/custom.xml") or zip.read(path, "meta.xml")):gsub("&quot;", '"')
        assert.truthy(prefs:find('style id="http://www.zotero.org/styles/nature"', 1, true)) -- (for Zotero's plugins too)
        local before = H.bytes(path)
        local r = top("citations: nature")
        api.nvim_buf_set_lines(0, r - 1, r, false, { "citations:" }) -- (emptied: not a style)
        local said = said_by(H.save)
        assert.truthy(said:find("write the citations' style after citations:", 1, true), said)
        assert.equals(before, H.bytes(path))
        api.nvim_buf_set_lines(0, r - 1, r, false, {}) -- (deleted: as it was)
        H.save()
        assert.equals(before, H.bytes(path))
      end)

      it("a colleague's, in a style neoffice hasn't (Zotero's settings name one it can't find): left as Zotero wrote them", function()
        local r = vim.fn.index(H.lines(), "Last paragraph.") + 1
        api.nvim_buf_set_lines(0, r - 1, r, false, { "Last paragraph [@doe2019].", "", "Others [@smith2020a].", "", "\\bibliography" })
        local p = vim.iter(ipairs(H.lines())):find(function(_, l) return l:match("^page:") end)
        api.nvim_buf_set_lines(0, p, p, false, { "citations: nature" }) -- (numbered: 1, 2)
        H.save()
        local part = ext == "docx" and "docProps/custom.xml" or "meta.xml"
        local text = zip.read(path, part):gsub("zotero%.org/styles/nature", "zotero.org") -- (as some documents have it)
        assert.truthy(text:gsub("&quot;", '"'):find('style id="http://www.zotero.org"', 1, true), text)
        zip.write(path, { [part] = text })
        H.reopen()
        assert.equals(0, #vim.tbl_filter(function(l) return l:match("^citations:") ~= nil end, H.lines()), table.concat(H.lines(), "\n")) -- (no style claimed)
        local before = H.bytes(path)
        H.save()
        assert.equals(before, H.bytes(path))
        -- one deleted: the other as it was ("2", not renumbered, nor in another style), the bibliography too
        r = vim.fn.index(H.lines(), "Last paragraph [@doe2019].") + 1
        api.nvim_buf_set_lines(0, r - 1, r, false, { "Last paragraph." })
        neo.config.citations = { style = "apa" } -- (yours, in setup(): not for a colleague's document)
        local said = said_by(H.save)
        assert.truthy(said:find("left as Zotero wrote them", 1, true), said)
        assert.equals("2", plain())
        assert.truthy(zip.read(path, H.MAIN[ext]):find("Vipera", 1, true)) -- (the deleted one's entry: Zotero's Refresh takes it out)
        assert.truthy((ext == "docx" and zip.read(path, "docProps/custom.xml") or zip.read(path, "meta.xml")):gsub("&quot;", '"'):find('style id="http://www.zotero.org"', 1, true))
        -- one added: refused, nothing written
        before = H.bytes(path)
        r = vim.fn.index(H.lines(), "Last paragraph.") + 1
        api.nvim_buf_set_lines(0, r - 1, r, false, { "Last paragraph [@roe2018]." }) -- (a new one)
        said = said_by(H.save)
        assert.truthy(said:find(("line %d: a citation can't be added"):format(r), 1, true), said)
        assert.equals(before, H.bytes(path))
        api.nvim_buf_set_lines(0, r - 1, r, false, { "Last paragraph." })
        -- the bibliography deleted: so; one added, refused
        local b = vim.fn.index(H.lines(), "\\bibliography") + 1
        api.nvim_buf_set_lines(0, b - 1, b, false, { "Bye." })
        H.save()
        before = H.bytes(path)
        api.nvim_buf_set_lines(0, b - 1, b, false, { "\\bibliography" })
        said = said_by(H.save)
        assert.truthy(said:find("a bibliography can't be added", 1, true), said)
        assert.equals(before, H.bytes(path))
        api.nvim_buf_set_lines(0, b - 1, b, false, { "Bye." })
        -- a style chosen at the top: all formatted in it
        p = vim.iter(ipairs(H.lines())):find(function(_, l) return l:match("^page:") end)
        api.nvim_buf_set_lines(0, p, p, false, { "citations: nature" })
        H.save()
        assert.equals("1", plain())
      end)

      it("one there isn't, or that puts citations in footnotes: the save says so and changes nothing", function()
        local notes = vim.fn.tempname()
        vim.fn.mkdir(notes, "p")
        vim.fn.writefile({ '<?xml version="1.0" encoding="utf-8"?>', '<style xmlns="http://purl.org/net/xbiblio/csl" class="note" version="1.0">', "<info><id>x</id></info>", "</style>" }, notes .. "/footnoted.csl")
        neo.config.citations = { styles = notes }
        local r = vim.iter(ipairs(H.lines())):find(function(_, l) return l:match("^page:") end) + 1 -- (after the page's line)
        local before = H.bytes(path)
        for _, case in ipairs({ { "citations: nowhere-to-be-found", "no citation style nowhere-to-be-found" }, { "citations: footnoted", "footnoted puts citations in footnotes" } }) do
          api.nvim_buf_set_lines(0, r - 1, r - 1, false, { case[1] })
          local said = said_by(H.save)
          assert.truthy(said:find(case[2], 1, true), said)
          assert.equals(before, H.bytes(path))
          api.nvim_buf_set_lines(0, r - 1, r, false, {})
        end
      end)

      it("completed by the language server, and one there isn't said there", function()
        local buf = api.nvim_get_current_buf()
        assert(vim.wait(2000, function() return #vim.lsp.get_clients({ bufnr = buf, name = "neoffice_ls" }) > 0 end))
        local r = vim.iter(ipairs(H.lines())):find(function(_, l) return l:match("^page:") end) + 1 -- (after the page's line)
        api.nvim_buf_set_lines(0, r - 1, r - 1, false, { "citations: na" })
        local params = { textDocument = { uri = vim.uri_from_bufnr(buf) }, position = { line = r - 1, character = #"citations: na" } }
        local labels = {}
        for _, res in pairs(vim.lsp.buf_request_sync(buf, "textDocument/completion", params, 2000) or {}) do
          for _, it in ipairs(res.result and (res.result.items or res.result) or {}) do
            labels[#labels + 1] = it.label
          end
        end
        assert.truthy(vim.tbl_contains(labels, "nature"), vim.inspect(labels))
        api.nvim_buf_set_lines(0, r - 1, r, false, { "citations: nowhere" })
        local found
        vim.wait(3000, function()
          for _, d in ipairs(vim.diagnostic.get(buf)) do
            found = found or d.message:find("no citation style nowhere", 1, true)
          end
          return found
        end)
        assert.truthy(found)
      end)
    end)

    it(ext .. ": made by manuscript.nvim (pandoc, its csl Global Ecology and Biogeography's): its style, shown, without Zotero", function()
      local dir = vim.fn.tempname()
      vim.fn.mkdir(dir, "p")
      vim.fn.writefile({ "---", "csl: global-ecology-and-biogeography.csl", "---", "", "First paragraph." }, dir .. "/in.md")
      assert(vim.system({ "pandoc", dir .. "/in.md", "-o", dir .. "/doc." .. ext }):wait().code == 0)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", dir .. "/refs.bib")
      neo.config.page, neo.config.styles = true, true -- (with the styles too, as usually)
      local style_dirs = cite.style_dirs
      cite.style_dirs = function() return { cite.BUNDLED } end -- (as with no Zotero)
      local ok, err = pcall(function()
        H.open(dir .. "/doc." .. ext)
        assert.truthy(vim.tbl_contains(H.lines(), "citations: global-ecology-and-biogeography"), table.concat(H.lines(), "\n"))
        local r = vim.fn.index(H.lines(), "First paragraph.") + 1
        api.nvim_buf_set_lines(0, r - 1, r, false, { "First paragraph [@doe2019]." })
        local said = said_by(H.reopen)
        assert.is_nil(said:find("isn't in", 1, true), said)
      end)
      cite.style_dirs = style_dirs
      neo.config.page, neo.config.styles = false, false
      assert(ok, err)
      local text = zip.read(dir .. "/doc." .. ext, H.MAIN[ext])
      assert.truthy(text:find(">(Doe &amp; Roe, 2019)<", 1, true) or text:find("(Doe &amp; Roe, 2019)", 1, true), "in its style: (Doe & Roe, 2019)")
    end)
  end
end)

describe("a citation moved with its paragraph (dd, p)", function()
  if not H.has_pandoc then
    return
  end
  for _, ext in ipairs({ "docx", "odt" }) do
    it(ext .. ": still shows its formatted text", function()
      local path = H.copy("rich." .. ext)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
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

-- Without waiting: pandoc takes a second or two to read a library of thousands of entries, and as
-- long to read some styles (Chicago's): neither is waited for again when it needn't be.
describe("citations without waiting", function()
  if not H.has_pandoc then
    return
  end
  local function pandoc_runs(fn) -- (the pandoc commands fn runs: { args, stdin })
    local runs, system = {}, vim.system
    vim.system = function(cmd, opts, ...)
      if cmd[1] == "pandoc" then
        runs[#runs + 1] = { args = table.concat(cmd, " "), stdin = opts and opts.stdin }
      end
      return system(cmd, opts, ...)
    end
    local ok, err = pcall(fn)
    vim.system = system
    assert(ok, err)
    return runs
  end
  local function whole(file) -- (as pandoc reads the whole file)
    return vim.json.decode(vim.system({ "pandoc", "--sandbox", "-f", "bibtex", "-t", "csljson", file }):wait().stdout)
  end
  local function same(a, b)
    return vim.deep_equal(vim.json.decode(vim.json.encode(a)), vim.json.decode(vim.json.encode(b)))
  end

  it("the .bib files: read once, kept on disk; read again where they changed only, as pandoc reads the whole file", function()
    local dir = vim.fn.tempname()
    vim.fn.mkdir(dir, "p")
    local file = dir .. "/lib.bib"
    local lines = vim.fn.readfile(H.FIXTURES .. "refs.bib")
    table.insert(lines, 1, "% exported by Zotero")
    vim.list_extend(lines, { "@comment{jabref-meta: x}", "@article{smith2020a, author={Smith, Other}, title={Twice}, year={2001}}" }) -- (a key twice: pandoc's first)
    vim.fn.writefile(lines, file)
    local items
    assert.equals(1, #pandoc_runs(function() items = cite._read_bib(file) end))
    assert.truthy(same(whole(file), items))
    cite._bib_cache[file] = nil -- (another session: from the disk, the file not even read)
    local again
    vim.uv.fs_chmod(file, tonumber("000", 8))
    local ok, runs0 = pcall(pandoc_runs, function() again = cite._read_bib(file) end)
    vim.uv.fs_chmod(file, tonumber("644", 8))
    assert(ok, runs0)
    assert.equals(0, #runs0)
    assert.truthy(same(items, again))
    -- an entry added (Zotero's Better BibTeX writes the file again), another edited
    lines[#lines + 1] = "@book{new2024, author={New, Ann}, title={Fresh}, publisher={P}, year={2024}}"
    lines[3] = lines[3]:gsub("Lizards in the shade", "Lizards in the dark")
    vim.fn.writefile(lines, file)
    local runs = pandoc_runs(function() items = cite._read_bib(file) end)
    assert.equals(1, #runs)
    assert.truthy(runs[1].stdin:find("new2024", 1, true) and runs[1].stdin:find("in the dark", 1, true), runs[1].stdin)
    assert.is_nil(runs[1].stdin:find("doe2019", 1, true)) -- (the rest: as before)
    assert.truthy(same(whole(file), items))
    -- one depending on another (@string): the whole file
    table.insert(lines, 2, '@string{eco = "Ecology"}')
    lines[#lines + 1] = "@article{str2020, author={Str, A}, title={S}, journal=eco, year={2020}}"
    vim.fn.writefile(lines, file)
    runs = pandoc_runs(function() items = cite._read_bib(file) end)
    assert.truthy(runs[1].args:find(file, 1, true), runs[1].args)
    assert.truthy(same(whole(file), items))
    assert.equals("Ecology", vim.iter(items):find(function(it) return it.id == "str2020" end)["container-title"])
  end)

  for _, ext in ipairs({ "docx", "odt" }) do
    it(ext .. ": formatted in the background as they are typed; the save takes what pandoc made, as it would have made it", function()
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
      local function typed(pause) -- (the document's text and citations, typed and saved)
        local path = H.copy("rich." .. ext)
        vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
        H.open(path)
        H.set(12, "Last [@smith2020a] and [see @doe2019, p. 3; @smith2020b], mine [@roe2018]{.full}.")
        local n = api.nvim_buf_line_count(0)
        api.nvim_buf_set_lines(0, n, n, false, { "", "\\bibliography" })
        if pause then
          api.nvim_exec_autocmds("TextChanged", { buffer = 0 })
          vim.wait(5000, function() return #cite._made.list > 0 end, 10) -- (typing pauses...)
        end
        local runs = pandoc_runs(H.save)
        local text = zip.read(path, H.MAIN[ext]):gsub('citationID[^,]*', ""):gsub('RND%w+', ""):gsub('w:id="%d+"', "")
        return runs, text
      end
      local function forget() -- (nothing made before)
        for k in pairs(cite._made) do
          cite._made[k] = k == "list" and {} or nil
        end
      end
      forget()
      local runs_now, now = typed(false)
      assert.truthy(vim.iter(runs_now):any(function(r) return r.args:find("--citeproc", 1, true) end))
      forget()
      local runs, later = typed(true)
      assert.same({}, vim.tbl_filter(function(r) return r.args:find("--citeproc", 1, true) end, runs))
      neo.config.citations = nil
      assert.truthy(later:find("Smith, 2020a", 1, true), "formatted")
      assert.equals(now, later)
    end)

    it(ext .. ": not formatted in the background when they haven't changed since it was opened", function()
      neo.config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
      local path = H.copy("rich." .. ext)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
      H.open(path)
      H.set(12, "Last [@smith2020a] and [@doe2019].")
      H.save()
      for k in pairs(cite._made) do -- (as in another session)
        cite._made[k] = k == "list" and {} or nil
      end
      H.open(path)
      vim.wait(100, function() return false end) -- (as opened: noted)
      H.set(1, "Other words.")
      api.nvim_exec_autocmds("TextChanged", { buffer = 0 })
      vim.wait(800, function() return false end)
      neo.config.citations = nil
      assert.same({}, cite._made.list)
    end)

    it(ext .. ": in no style named, chicago-author-date's (what Zotero's preferences then say), at the first save as at the next", function()
      local path = H.copy("rich." .. ext)
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
      local style_dirs = cite.style_dirs
      cite.style_dirs = function() return { cite.BUNDLED } end
      local ok, err = pcall(function()
        H.open(path)
        H.set(12, "Last [@roe2018].")
        local n = api.nvim_buf_line_count(0)
        api.nvim_buf_set_lines(0, n, n, false, { "", "\\bibliography" })
        H.reopen()
        local function text() return (zip.read(path, H.MAIN[ext]):gsub("<[^>]*>", "")) end
        assert.truthy(text():find("Copeia, ahead of print", 1, true), "its Chicago (pandoc's own says Copeia.)")
        H.set(12, "Last [@roe2018] and [@doe2019].")
        H.reopen()
        assert.truthy(text():find("Copeia, ahead of print", 1, true))
      end)
      cite.style_dirs = style_dirs
      assert(ok, err)
    end)
  end
end)
