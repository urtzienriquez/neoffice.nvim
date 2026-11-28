-- neoffice.read: documents for other plugins (each paragraph as sent and as revised, its comments).
local H = dofile("tests/helpers.lua")
local read = require("neoffice.read")
local api = vim.api

local function text(chars)
  return table.concat(vim.tbl_map(function(c) return c.ch end, chars))
end

describe("neoffice.read", function()
  it("tells documents, their file and whether they have tracked changes", function()
    local path = H.copy("rich.docx")
    local buf = H.open(path)
    assert.is_true(read.is_document(buf))
    assert.equals(path, read.path(buf))
    assert.is_true(read.has_changes(buf))
    vim.cmd("enew")
    assert.is_false(read.is_document(api.nvim_get_current_buf()))
    assert.is_nil(read.paragraphs(api.nvim_get_current_buf()))
  end)

  it("gives each paragraph as sent and as revised, with its formatting and comments", function()
    local buf = H.open(H.copy("rich.docx"))
    H.set(12, "Last paragraph.")
    H.save()
    vim.cmd("Neoffice track on")
    H.replace(12, "Last", "*Final*")
    local p = read.paragraphs(buf)
    assert.equals("Last paragraph.", text(p[12].sent))
    assert.equals("Final paragraph.", text(p[12].revised))
    assert.is_true(p[12].revised[1].i)
    local commented = vim.iter(p):find(function(x) return #x.comments > 0 end)
    assert.equals("Alice", commented.comments[1].author)
    assert.is_false(commented.comments[1].resolved)
  end)

  it("leaves nothing behind: a document read, or closed, keeps no autocommands", function()
    local function ours()
      return #vim.tbl_filter(function(a) return a.group_name and a.group_name:match("^neoffice_%d+$") end, api.nvim_get_autocmds({}))
    end
    vim.cmd("silent! %bwipeout!")
    vim.wait(0)
    local before = ours()
    for _ = 1, 3 do
      assert(read.file(H.copy("rich.docx")))
    end
    local buf = H.open(H.copy("rich.odt"))
    assert.truthy(ours() > before) -- (an open document has its own)
    api.nvim_buf_delete(buf, { force = true })
    vim.wait(50, function() return ours() == before end)
    assert.equals(before, ours())
  end)

  if H.has_pandoc then
    it("gives a citation of the .bib files as one character, its items and whether in full", function()
      local path = H.copy("rich.docx")
      vim.uv.fs_copyfile(H.FIXTURES .. "refs.bib", vim.fs.dirname(path) .. "/refs.bib")
      require("neoffice").config.citations = { style = "neoffice-test-author-date", styles = H.FIXTURES }
      local buf = H.open(path)
      H.set(12, "See [see @doe2019, p. 3; -@roe2018] and [@smith2020a]{.full}.")
      H.reopen() -- (as Zotero's citations in the file: read back)
      buf = api.nvim_get_current_buf()
      require("neoffice").config.citations = nil
      local p = read.paragraphs(buf)[12]
      local cites = vim.tbl_filter(function(c) return c.cite end, p.revised)
      assert.equals(2, #cites)
      assert.same({ { key = "doe2019", prefix = "see", suffix = ", p. 3" }, { key = "roe2018", prefix = "", suffix = "", suppress = true } }, cites[1].cite.items)
      assert.is_nil(cites[1].cite.full)
      assert.equals("", cites[1].ch)
      assert.is_true(cites[2].cite.full)
      assert.equals("See  and .", text(p.revised))
    end)
  end

  it("reads a document file, and says why it can't", function()
    local paragraphs = read.file(H.copy("rich.odt"))
    assert.truthy(#paragraphs > 5)
    local none, err = read.file(vim.fn.tempname() .. "/missing.docx")
    assert.is_nil(none)
    assert.truthy(err)
  end)
end)
