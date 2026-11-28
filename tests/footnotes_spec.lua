
describe("docx footnotes, kept whole", function()
  local H = dofile("tests/helpers.lua")
  local zip = require("neoffice.zip")
  local api = vim.api
  local ITALIC = '<w:t xml:space="preserve">The first </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>note.</w:t></w:r>'
  local function with(rep)
    return H.copy("layout.docx", function(name, text)
      if name == "word/footnotes.xml" then
        return (text:gsub('<w:t xml:space="preserve">The first note.</w:t></w:r>', function() return rep end, 1))
      end
      return text
    end)
  end

  it("aren't written again when text is typed right before them (italic words kept, its id)", function()
    local path = with(ITALIC)
    H.open(path)
    local r = H.row(9)
    local col = H.lines()[r]:find("^[", 1, true) - 1
    api.nvim_buf_set_text(0, r - 1, col, r - 1, col, { "s" })
    H.replace(9, "A claims", "A bold claims") -- (and the word before it replaced)
    H.save()
    local notes = zip.read(path, "word/footnotes.xml")
    assert.truthy(notes:find('w:id="20"', 1, true) and notes:find("<w:i/>", 1, true), notes)
  end)

  it("show a citation's text, not its code, nor deleted words; edited, refused rather than flattened", function()
    local path = with('<w:t xml:space="preserve">The first note </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM {"x":1}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Smith 2020)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:del w:id="99" w:author="A" w:date="2020-01-01T00:00:00Z"><w:r><w:delText>gone words</w:delText></w:r></w:del>')
    H.open(path)
    assert.truthy(H.paras()[9]:find("^[The first note (Smith 2020)]", 1, true), H.paras()[9])
    local before = H.bytes(path)
    H.replace(9, "The first note", "The 1st note")
    local said, notify = {}, vim.notify
    vim.notify = function(m) said[#said + 1] = m end
    H.save()
    vim.notify = notify
    assert.truthy(table.concat(said, "\n"):find("can't edit without losing it", 1, true), table.concat(said, "\n"))
    assert.equals(before, H.bytes(path))
  end)

  it("in one formatting are edited, that formatting kept", function()
    local path = with('<w:t xml:space="preserve">The first note.</w:t></w:r>')
    H.open(path)
    H.replace(9, "The first note.", "The edited note.")
    H.reopen()
    assert.truthy(H.paras()[9]:find("^[The edited note.]", 1, true), H.paras()[9])
  end)

  it("deleted, then brought back by undo after a new one: their own text, not the new one's, as they were", function()
    local path = H.copy("layout.docx", function(name, text) -- (its last word in italics)
      if name == "word/footnotes.xml" then
        return (text:gsub('(<w:t[^>]*>)The second note.</w:t></w:r>', '%1The second </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>note.</w:t></w:r>', 1))
      end
      return text
    end)
    H.open(path)
    H.replace(9, "^[The second note.]", "")
    H.save()
    H.replace(10, "See", "See^[Brand new.]")
    H.save()
    vim.cmd("silent undo")
    require("neoffice.changes").after_edit(api.nvim_get_current_buf())
    vim.cmd("silent undo")
    require("neoffice.changes").after_edit(api.nvim_get_current_buf())
    H.save()
    H.open(path)
    assert.truthy(H.paras()[9]:find("another^[The second note.]", 1, true), H.paras()[9])
    assert.truthy(zip.read(path, "word/footnotes.xml"):find("<w:i/>", 1, true)) -- (its italics too)
  end)
end)
