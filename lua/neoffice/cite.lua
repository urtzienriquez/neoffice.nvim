-- Citations from .bib files, as Zotero's Word and LibreOffice plugins write them: `[@smith2020]`,
-- `[see @doe2019, p. 3; -@roe2018]` in the buffer (pandoc's syntax, as in R Markdown); in the file, a
-- Zotero citation (its code: "ITEM CSL_CITATION {json}", the CSL JSON of each item from the .bib, so
-- that a collaborator's Zotero refreshes it) showing the text pandoc's citeproc formats in the
-- document's style, all its citations together (numbers, "2020a"...), and its bibliography. Zotero
-- itself isn't needed: it organizes the library, Better BibTeX exports the .bib.
-- `[@key]{.full}` is the reference in full, as the bibliography has it (a grant's "my publications"):
-- a field of neoffice's own (Zotero leaves it alone, it isn't in the bibliography).
local M = {}

M.SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"

-- ── The buffer's syntax ──────────────────────────────────────────────────────

-- A key (pandoc's): letters, digits, "_", and punctuation inside it, not at its end.
local KEY = "[%w_][%w_:%.#%$%%&%-%+%?<>~/]*"

-- The items of a citation's brackets (what is between "[" and "]"): { { key, prefix, suffix,
-- suppress } } (prefix: "see"; suffix: ", p. 3"; suppress: "-@key", the author not said), or nil
-- if a part has no key (then it isn't a citation: "[a link]", "[see above]").
function M.parse(inside)
  local items = {}
  for part in (inside .. ";"):gmatch("([^;]*);") do
    local pre, minus, key, suf = part:match("^(.-)(%-?)@(" .. KEY .. ")(.*)$")
    if not key or pre:find("@", 1, true) then
      return nil
    end
    while key:match("[:%.#%$%%&%-%+%?<>~/]$") do -- (its last character: punctuation after it)
      suf, key = key:sub(-1) .. suf, key:sub(1, -2)
    end
    if pre ~= "" and not pre:match("%s$") then -- (the @ starts a word: "x@y.org" is an address)
      return nil
    end
    items[#items + 1] = { key = key, prefix = vim.trim(pre), suffix = (suf:gsub("%s+$", "")), suppress = minus == "-" or nil }
  end
  return #items > 0 and items or nil
end

-- (`full`: the references in full, "[@key]{.full}")
function M.render(items, full)
  local parts = {}
  for _, it in ipairs(items) do
    parts[#parts + 1] = (it.prefix ~= "" and it.prefix .. " " or "") .. (it.suppress and "-" or "") .. "@" .. it.key .. (it.suffix or "")
  end
  return "[" .. table.concat(parts, "; ") .. "]" .. (full and M.FULL or "")
end
M.FULL = "{.full}"

-- ── Zotero's code ───────────────────────────────────────────────────────────

local LABELS = { -- (a locator's label, as written: CSL's)
  ["p."] = "page", ["pp."] = "page", p = "page", pp = "page", page = "page", pages = "page",
  ["ch."] = "chapter", ["chap."] = "chapter", chapter = "chapter", ["sec."] = "section", section = "section",
  ["fig."] = "figure", figure = "figure", ["vol."] = "volume", volume = "volume", ["n."] = "note", note = "note",
}
local SHORT = { page = "p.", chapter = "chap.", section = "sec.", figure = "fig.", volume = "vol.", note = "n." }

local function random_id(n)
  local chars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
  local bytes = vim.uv.random(n) or tostring(vim.uv.hrtime()):rep(2)
  local out = {}
  for k = 1, n do
    local b = bytes:byte(k) or k
    out[k] = chars:sub(b % #chars + 1, b % #chars + 1)
  end
  return table.concat(out)
end
M.random_id = random_id

-- A citation's code (its JSON, a string): `items` (see M.parse), `refs` (key -> CSL JSON item),
-- `text` what it shows; `old` the JSON it had (its id and its items' links kept).
function M.code(items, refs, text, old)
  local before = {}
  for _, it in ipairs(old and old.citationItems or {}) do
    local data = it.itemData or {}
    before[data["citation-key"] or data.id or ""] = it
  end
  local out = {
    citationID = old and old.citationID or random_id(8),
    properties = { formattedCitation = text or "", plainCitation = text or "", noteIndex = 0 },
    citationItems = {},
    schema = M.SCHEMA,
  }
  for _, it in ipairs(items) do
    local data = vim.deepcopy(refs[it.key] or {})
    data.id, data["citation-key"] = it.key, it.key
    local entry = { id = it.key, uris = before[it.key] and before[it.key].uris or nil, itemData = data }
    if before[it.key] and type(before[it.key].id) == "number" then -- (one of the library: as Zotero linked it)
      entry.id = before[it.key].id
    end
    if it.prefix ~= "" then
      entry.prefix = it.prefix
    end
    local label, locator = (it.suffix or ""):match("^,?%s*(%a+%.?)%s+(.-)%s*$")
    if label and LABELS[label:lower()] and locator ~= "" then
      entry.label, entry.locator = LABELS[label:lower()], locator
    elseif (it.suffix or "") ~= "" then
      entry.suffix = it.suffix
    end
    entry["suppress-author"] = it.suppress or nil
    out.citationItems[#out.citationItems + 1] = entry
  end
  return vim.json.encode(out), out
end

-- The start of a citation's code (then its JSON): Zotero's; a reference in full, neoffice's (as
-- Zotero's, but another name: Zotero's plugins don't take it for one of theirs, never reformat it).
M.CODE = { item = "ZOTERO_ITEM CSL_CITATION ", full = "NEOFFICE_FULLCITE CSL_CITATION " }

-- A Zotero field's code ("ADDIN ZOTERO_ITEM CSL_CITATION {...}", "ZOTERO_ITEM CSL_CITATION {...}
-- RNDabc", "ZOTERO_BIBL {...} CSL_BIBLIOGRAPHY"...): "item" and its JSON (and true when it is a
-- reference in full), "bibl", or nil.
function M.parse_code(code)
  code = vim.trim(code or ""):gsub("^ADDIN%s+", "")
  if code:match("^ZOTERO_BIBL") then
    return "bibl"
  end
  local name, json = code:match("^([%u_]+)%s+CSL_CITATION%s+(%b{})")
  if name ~= "ZOTERO_ITEM" and name ~= "NEOFFICE_FULLCITE" then
    return nil
  end
  local ok, data = pcall(vim.json.decode, json or "")
  if ok and type(data) == "table" and type(data.citationItems) == "table" then
    return "item", data, name == "NEOFFICE_FULLCITE"
  end
end

-- The items of a Zotero citation as the buffer shows them, each by the key of the .bib entry it
-- is (`entries`: see M.entries); nil if one isn't any.
function M.items_of(data, entries)
  local items = {}
  for _, it in ipairs(data.citationItems or {}) do
    local key = M.key_of(it.itemData or {}, entries)
    if not key then
      return nil
    end
    local suffix = it.suffix and ((it.suffix:match("^[,;%s]") and "" or " ") .. it.suffix) or ""
    if it.locator and it.locator ~= "" then
      suffix = ", " .. (SHORT[it.label or "page"] or (it.label or "p.")) .. " " .. it.locator .. suffix
    end
    items[#items + 1] = { key = key, prefix = it.prefix or "", suffix = suffix, suppress = it["suppress-author"] or nil }
  end
  return #items > 0 and items or nil
end

local function norm(s)
  return type(s) == "string" and s:lower():gsub("[%s%p]+", " "):gsub("^ ", ""):gsub(" $", "") or nil
end
local function year_of(data)
  local parts = data.issued and data.issued["date-parts"]
  return parts and parts[1] and parts[1][1] and tostring(parts[1][1]) or nil
end
-- The key of the .bib entry a CSL JSON item is: its citation key; else the entry of its DOI, or of
-- its title and year.
function M.key_of(data, entries)
  local key = data["citation-key"] or (type(data.id) == "string" and data.id or nil)
  if key and entries.by_key[key] then
    return key
  end
  if data.DOI and entries.by_doi[data.DOI:lower()] then
    return entries.by_doi[data.DOI:lower()]
  end
  local title = norm(data.title)
  return title and entries.by_title[title .. "|" .. (year_of(data) or "")] or nil
end

-- The items of a Zotero citation that isn't of entries of the .bib files: by its own data (Zotero's,
-- kept in it), under keys of their own added to `refs` (to format it with the others).
function M.embedded_items(data, refs)
  local items = {}
  for _, it in ipairs(data.citationItems or {}) do
    local n = 1
    while refs["neofficeref" .. n] do
      n = n + 1
    end
    local key = "neofficeref" .. n
    refs[key] = vim.deepcopy(it.itemData or { type = "document", title = "?" })
    local suffix = it.suffix and ((it.suffix:match("^[,;%s]") and "" or " ") .. it.suffix) or ""
    if it.locator and it.locator ~= "" then
      suffix = ", " .. (SHORT[it.label or "page"] or (it.label or "p.")) .. " " .. it.locator .. suffix
    end
    items[#items + 1] = { key = key, prefix = it.prefix or "", suffix = suffix, suppress = it["suppress-author"] or nil }
  end
  return items
end

-- What a document's citations are (to tell whether they changed since it was written): each one's
-- items, the bibliography, the style.
function M.signature(fields, style)
  local out = { style or "" }
  for _, f in ipairs(fields) do
    if f.kind == "bibl" then
      out[#out + 1] = "BIBL"
    else
      out[#out + 1] = f.full and "FULL" or "CITE"
      local items = {}
      for _, it in ipairs(f.data.citationItems or {}) do
        local d = it.itemData or {}
        items[#items + 1] = table.concat({ tostring(d["citation-key"] or d.id or (it.uris or {})[1] or it.id), it.locator or "", it.label or "",
          it.prefix or "", it.suffix or "", tostring(it["suppress-author"] or "") }, "|")
      end
      out[#out + 1] = table.concat(items, ";")
    end
  end
  return table.concat(out, "\n")
end

-- ── The .bib files ──────────────────────────────────────────────────────────

-- The .bib files of a document: those setup() names (citations.bib_files), citeref's if it has any,
-- and those beside the document (first: its own entries over the library's).
function M.bib_files(doc_path)
  local out, seen = {}, {}
  local function add(file)
    file = vim.fs.normalize(file)
    if not seen[file] and vim.uv.fs_stat(file) then
      seen[file], out[#out + 1] = true, file
    end
  end
  for _, f in ipairs(vim.fn.glob(vim.fs.dirname(doc_path) .. "/*.bib", true, true)) do
    add(f)
  end
  local cfg = require("neoffice").config.citations or {}
  local files = cfg.bib_files
  if files == nil then -- (citeref's, if set up)
    local ok, citeref = pcall(require, "citeref.config")
    local cfg_ok, c = false, nil
    if ok and type(citeref) == "table" and type(citeref.get) == "function" then
      cfg_ok, c = pcall(citeref.get)
    end
    files = cfg_ok and type(c) == "table" and c.bib_files or nil
  end
  for _, f in ipairs(type(files) == "string" and { files } or files or {}) do
    add(f)
  end
  return out
end

-- A .bib file's entries as pandoc converts them (CSL JSON), kept in memory and on disk: a library
-- of thousands takes pandoc a second or two, so it is converted again only where it changed (as
-- Zotero's Better BibTeX writes it again when an item is added: that entry alone).
-- (each entry is converted on its own, as pandoc would in the whole file, unless one depends on
-- another: @string, @preamble, crossref, xdata; then the whole file each time it changes)
local bib_cache = {} -- file -> { stamp, items }
local BIB_CACHE_VERSION = 1
local function stamp_of(stat)
  local exe = vim.fn.exepath("pandoc")
  local p = exe ~= "" and vim.uv.fs_stat(exe)
  return table.concat({ stat.mtime.sec, stat.mtime.nsec, stat.size, p and p.mtime.sec or 0, p and p.size or 0 }, ":")
end
local function bib_cache_file(file)
  return vim.fn.stdpath("cache") .. "/neoffice-bib/" .. vim.fn.sha256(file) .. ".json"
end
-- The entries of a .bib's text, each its own text (from its "@" to the next's), or nil if they
-- can't be converted one by one.
local function bib_chunks(text)
  local chunks, cur = {}, nil
  for line in (text .. "\n"):gmatch("(.-)\r?\n") do
    local kind = line:match("^%s*@(%a+)%s*[{(]")
    if kind then
      cur = { kind = kind:lower(), key = line:match("^%s*@%a+%s*[{(]%s*([^,%s]+)"), lines = {} }
      chunks[#chunks + 1] = cur
    end
    if cur then
      cur.lines[#cur.lines + 1] = line
    end
  end
  local out = {}
  for _, c in ipairs(chunks) do
    local t = table.concat(c.lines, "\n")
    local plain = t:gsub("\\[{}]", "")
    local _, open = plain:gsub("{", "")
    local _, close = plain:gsub("}", "")
    if c.kind == "string" or c.kind == "preamble" or c.kind == "xdata" or open ~= close
      or t:find("[%s,]crossref%s*=") or t:find("[%s,]xdata%s*=") or t:find("[%s,]xref%s*=") then
      return nil
    end
    if c.kind ~= "comment" then
      if not c.key then
        return nil
      end
      out[#out + 1] = { key = c.key, text = t }
    end
  end
  return out
end
local function pandoc_bib(args, input)
  local r = vim.system(vim.list_extend({ "pandoc", "--sandbox", "-f", "bibtex", "-t", "csljson" }, args), { stdin = input }):wait()
  return r
end
local function read_bib(file)
  local stat = vim.uv.fs_stat(file)
  assert(stat, "no such .bib file: " .. file)
  local stamp = stamp_of(stat)
  local c = bib_cache[file]
  if c and c.stamp == stamp then
    return c.items
  end
  local disk_file = bib_cache_file(file)
  local disk
  if not c then
    local ok, data = pcall(function() return vim.json.decode(table.concat(vim.fn.readfile(disk_file, "b"), "\n")) end)
    disk = ok and type(data) == "table" and data.version == BIB_CACHE_VERSION and data or nil
    if disk and disk.stamp == stamp then
      local items = disk.items or {}
      for _, k in ipairs(disk.items and {} or disk.chunks or {}) do
        if k.item then
          items[#items + 1] = k.item
        end
      end
      bib_cache[file] = { stamp = stamp, items = items, chunks = disk.chunks }
      return items
    end
  else
    disk = c
  end
  local text = table.concat(vim.fn.readfile(file, "b"), "\n")
  local chunks = bib_chunks(text)
  local items
  if chunks then -- (only the entries not converted before)
    local known = {}
    for _, k in ipairs(disk and disk.chunks or {}) do
      known[k.text] = k.item
    end
    local missing = {}
    for _, k in ipairs(chunks) do
      if known[k.text] ~= nil then
        k.item = known[k.text]
      else
        missing[#missing + 1] = k
      end
    end
    if #missing > 0 then
      local r = pandoc_bib({}, table.concat(vim.tbl_map(function(k) return k.text end, missing), "\n\n"))
      assert(r.code == 0, ("pandoc couldn't read %s: %s"):format(file, vim.trim(r.stderr or "")))
      -- (pandoc's, in their order: each its entry's, by its key; one it made nothing of, false, as
      -- in the whole file)
      local made, n = vim.json.decode(r.stdout ~= "" and r.stdout or "[]"), 1
      for _, k in ipairs(missing) do
        if made[n] and made[n].id == k.key then
          k.item, n = made[n], n + 1
        else
          k.item = false
        end
      end
      assert(n > #made, ("pandoc read %s's entries otherwise than one by one"):format(file))
    end
    items = {}
    for _, k in ipairs(chunks) do
      if k.item then
        items[#items + 1] = k.item
      end
    end
  else
    local r = pandoc_bib({ file })
    assert(r.code == 0, ("pandoc couldn't read %s: %s"):format(file, vim.trim(r.stderr or "")))
    items = vim.json.decode(r.stdout ~= "" and r.stdout or "[]")
  end
  bib_cache[file] = { stamp = stamp, items = items, chunks = chunks }
  vim.fn.mkdir(vim.fs.dirname(disk_file), "p")
  local tmp = disk_file .. ".tmp" .. vim.uv.os_getpid()
  if vim.fn.writefile({ vim.json.encode({ version = BIB_CACHE_VERSION, stamp = stamp, items = not chunks and items or nil, chunks = chunks }) }, tmp, "b") == 0 then
    vim.uv.fs_rename(tmp, disk_file)
  end
  return items
end
M._read_bib = read_bib -- (tests)
M._bib_cache = bib_cache

-- The entries of these .bib files: { by_key = key -> CSL JSON item, by_doi, by_title }.
function M.entries(files)
  local out = { by_key = {}, by_doi = {}, by_title = {} }
  for _, file in ipairs(files) do
    for _, item in ipairs(read_bib(file)) do
      local key = item.id
      if key and not out.by_key[key] then
        out.by_key[key] = item
        if item.DOI then
          out.by_doi[item.DOI:lower()] = out.by_doi[item.DOI:lower()] or key
        end
        local title = norm(item.title)
        if title then
          local k = title .. "|" .. (year_of(item) or "")
          out.by_title[k] = out.by_title[k] or key
        end
      end
    end
  end
  return out
end

-- ── Styles ──────────────────────────────────────────────────────────────────

-- neoffice's own styles (styles/ in the plugin: the commonest, see its README), after yours.
M.BUNDLED = (debug.getinfo(1, "S").source:sub(2):match("^(.*)/lua/neoffice/cite%.lua$") or ".") .. "/styles"

-- The folders styles are looked for in, in order: citations.styles's (one or a list), Zotero's,
-- neoffice's own.
function M.style_dirs()
  local cfg = require("neoffice").config.citations or {}
  local dirs = {}
  for _, dir in ipairs(type(cfg.styles) == "table" and cfg.styles or { cfg.styles }) do
    dirs[#dirs + 1] = vim.fs.normalize(dir)
  end
  dirs[#dirs + 1] = vim.fs.normalize("~/Zotero/styles")
  for _, dir in ipairs(vim.fn.glob("~/.zotero/zotero/*/zotero/styles", true, true)) do
    dirs[#dirs + 1] = dir
  end
  dirs[#dirs + 1] = M.BUNDLED
  return dirs
end

-- A style's name, as the top's line says it: "apa" for "http://www.zotero.org/styles/apa", for
-- "~/journals/apa.csl".
function M.style_name(style)
  return style and (style:match("styles/([^/?#]+)$") or vim.fs.basename(style):gsub("%.csl$", "")) or nil
end

-- The CSL file of a style ("nature", "http://www.zotero.org/styles/nature", or a .csl file): in
-- the first of M.style_dirs that has it; nil if none (pandoc's own: Chicago author-date).
function M.style_file(style)
  if not style or style == "" then
    return nil
  end
  if style:match("%.csl$") and vim.uv.fs_stat(vim.fs.normalize(style)) then
    return vim.fs.normalize(style)
  end
  local name = style:match("styles/([^/?#]+)$") or style
  if name:find("[/\\]") or name:match("^%.") then -- (a name, not a path out of the folders)
    return nil
  end
  for _, dir in ipairs(M.style_dirs()) do
    local file = dir .. "/" .. name .. ".csl"
    if vim.uv.fs_stat(file) then
      return file
    end
  end
end

-- The names of the styles there are (for completion, and to say which there are).
function M.style_names()
  local seen, out = {}, {}
  for _, dir in ipairs(M.style_dirs()) do
    for _, file in ipairs(vim.fn.glob(dir .. "/*.csl", true, true)) do
      local name = vim.fs.basename(file):gsub("%.csl$", "")
      if not seen[name] then
        seen[name], out[#out + 1] = true, name
      end
    end
  end
  table.sort(out)
  return out
end

-- Zotero's document preferences (Word's and LibreOffice's ZOTERO_PREF_n): the style's id.
function M.style_of_prefs(data)
  return data and data:match('<style[^>]-id="([^"]+)"')
end
-- Zotero's preferences `old` (as M.prefs writes them) with the style `style` instead: the rest as
-- they were.
function M.prefs_with_style(old, style, field_type)
  local new = M.prefs(style, field_type)
  local id = new:match('<style[^>]-id="([^"]+)"')
  if old and old:find('<style[^>]-id="[^"]*"') then
    return (old:gsub('(<style[^>]-id=")[^"]*(")', function(a, b) return a .. id .. b end, 1))
  end
  return new
end
function M.prefs(style, field_type)
  local file = style and not style:match("^https?://") and M.style_file(style)
  local own = file and (table.concat(vim.fn.readfile(file, "", 40), "\n"):match("<info>.-<id>%s*(.-)%s*</id>")) -- (the style's id, as Zotero knows it)
  local id = own or style and (style:match("^https?://") and style or "http://www.zotero.org/styles/" .. (style:match("([^/]+)%.csl$") or style)) or "http://www.zotero.org/styles/chicago-author-date"
  return ('<data data-version="3" zotero-version="7.0"><session id="%s"/><style id="%s" locale="en-US" hasBibliography="1" bibliographyStyleHasBeenSet="1"/>'
    .. '<prefs><pref name="fieldType" value="%s"/><pref name="automaticJournalAbbreviations" value="true"/></prefs></data>'):format(random_id(8), vim.fn.escape(id, '"'), field_type)
end

-- ── Formatting (pandoc's citeproc) ─────────────────────────────────────────

-- Formatted text (pandoc's inlines) as neoffice's pieces: { { text, i, b, u, s, sup, sub } }.
local skip_space = false
local function pieces_of(inlines, flags, out)
  out = out or {}
  flags = flags or {}
  local function text(s)
    local last = out[#out]
    if last and vim.deep_equal(last.flags, flags) then
      last.text = last.text .. s
    else
      out[#out + 1] = { text = s, flags = flags }
    end
  end
  local WRAP = { Emph = "i", Strong = "b", Underline = "u", Strikeout = "s", Superscript = "sup", Subscript = "sub" }
  for _, el in ipairs(inlines) do
    local t, c = el.t, el.c
    if skip_space and (t == "Space" or t == "SoftBreak") then -- (none after that tab)
      t = nil
    end
    skip_space = false
    if t == nil then
    elseif t == "Str" then
      text(c)
    elseif t == "Space" or t == "SoftBreak" or t == "LineBreak" then
      text(" ")
    elseif WRAP[t] then
      pieces_of(c, vim.tbl_extend("force", flags, { [WRAP[t]] = true }), out)
    elseif t == "SmallCaps" then
      pieces_of(c, flags, out)
    elseif t == "Quoted" then
      local q = c[1].t == "SingleQuote" and { "‘", "’" } or { "“", "”" }
      text(q[1])
      pieces_of(c[2], flags, out)
      text(q[2])
    elseif t == "Span" then
      local classes = c[1][2] or {}
      if vim.tbl_contains(classes, "csl-right-inline") and #out > 0 then -- (a number, then the entry: a tab between)
        out[#out].text = out[#out].text:gsub("%s+$", "")
        text("\t")
        skip_space = true
      end
      pieces_of(c[2], flags, out)
    elseif t == "Link" or t == "Cite" then
      pieces_of(c[t == "Link" and 2 or 2], flags, out)
    elseif t == "Code" or t == "Math" or t == "RawInline" then
      text(c[2])
    elseif t == "Note" then
      error("a style that puts citations in footnotes isn't supported yet: choose an author-date or numbered one")
    end
  end
  return out
end
M.pieces_of = pieces_of

local function plain(pieces)
  return table.concat(vim.tbl_map(function(p) return p.text end, pieces))
end
M.plain = plain

-- pandoc's citeproc on markdown `md` (lines), with `refs` and the style of `csl`: its blocks.
-- (a style can take pandoc a second or more to read, Chicago's: what it made of the same input is
-- kept, and M.prefetch has it made in the background as citations are typed, for the save to take)
local made = { list = {} } -- input -> { job, result }, the last few
local encoded = setmetatable({}, { __mode = "k" }) -- item -> its JSON (the .bib's items don't change)
local function citeproc_input(md, refs, csl)
  local keys = vim.tbl_keys(refs)
  table.sort(keys)
  local list = {}
  for _, key in ipairs(keys) do
    local item = refs[key]
    if item.id == key then
      encoded[item] = encoded[item] or vim.json.encode(item)
      list[#list + 1] = encoded[item]
    else
      local copy = vim.deepcopy(item)
      copy.id = key
      list[#list + 1] = vim.json.encode(copy)
    end
  end
  local stat = csl and vim.uv.fs_stat(csl)
  local refs_json = "[" .. table.concat(list, ",") .. "]"
  local text = table.concat(md, "\n")
  return table.concat({ csl or "", stat and stat.mtime.sec or "", stat and stat.mtime.nsec or "", stat and stat.size or "", text, refs_json }, "\0"),
    refs_json, text
end
local function citeproc_start(key, refs_json, text, csl, wait)
  local dir = vim.fn.tempname()
  vim.fn.mkdir(dir, "p")
  vim.fn.writefile({ refs_json }, dir .. "/refs.json", "b")
  vim.fn.writefile(vim.split(text, "\n"), dir .. "/in.md")
  local cmd = { "pandoc", "--sandbox", "-f", "markdown", "-t", "json", "--citeproc", "--bibliography=" .. dir .. "/refs.json" }
  if csl then
    cmd[#cmd + 1] = "--csl=" .. csl
  end
  cmd[#cmd + 1] = dir .. "/in.md"
  local entry = {}
  made[key] = entry
  table.insert(made.list, key)
  while #made.list > 12 do
    local old = table.remove(made.list, 1)
    if made[old] and made[old].result then
      made[old] = nil
    else
      table.insert(made.list, old) -- (still running: kept until it is done)
      break
    end
  end
  local function done(r)
    entry.result = r
    vim.schedule(function() vim.fn.delete(dir, "rf") end)
  end
  if wait then
    local r = vim.system(cmd):wait()
    entry.result = r
    vim.fn.delete(dir, "rf")
  else
    entry.job = vim.system(cmd, {}, done)
  end
  return entry
end
local function citeproc(md, refs, csl)
  local key, refs_json, text = citeproc_input(md, refs, csl)
  local entry = made[key]
  if entry and not entry.result and entry.job then -- (being made in the background: waited for)
    entry.result = entry.job:wait()
  end
  if not entry or entry.result.code ~= 0 then -- (not made, or made with an error: made again, as now)
    entry = citeproc_start(key, refs_json, text, csl, true)
  end
  local r = entry.result
  assert(r.code == 0, "pandoc couldn't format the citations: " .. vim.trim(r.stderr or ""))
  return vim.json.decode(r.stdout).blocks
end
M._made = made -- (tests)

-- The entries of a bibliography (pandoc's "refs" Div in `blocks`): key -> inlines, and in order.
-- (`bare`: without the number numbered styles put before each, "1.", and its tab)
local function entries_of(blocks, bare)
  local by_key, list = {}, {}
  for _, block in ipairs(blocks) do
    if block.t == "Div" and block.c[1][1] == "refs" then
      for _, entry in ipairs(block.c[2]) do
        if entry.t == "Div" then
          local inlines = {}
          for _, b in ipairs(entry.c[2]) do
            if b.t == "Para" or b.t == "Plain" then
              for _, el in ipairs(b.c) do
                local classes = el.t == "Span" and el.c[1][2] or {}
                if bare and vim.tbl_contains(classes, "csl-left-margin") then
                elseif bare and vim.tbl_contains(classes, "csl-right-inline") then -- (no tab before it then)
                  vim.list_extend(inlines, el.c[2])
                else
                  inlines[#inlines + 1] = el
                end
              end
            end
          end
          list[#list + 1] = inlines
          by_key[(entry.c[1][1] or ""):gsub("^ref%-", "")] = inlines
        end
      end
    end
  end
  return by_key, list
end

-- The text of each citation (`cits`: { { items, full } }, in the document's order) and of the
-- bibliography (`bib`: wanted), as pandoc's citeproc makes them from `refs` (key -> CSL JSON item)
-- in the style of `csl` (a file; nil: pandoc's own): { texts = { pieces }, bibliography = { pieces } }.
-- A citation `full` is its references as the bibliography has them (not counted among the others:
-- not numbered, not in the bibliography).
local function format_inputs(cits, bib)
  local md, short, full_keys, seen = {}, {}, {}, {}
  for j, c in ipairs(cits) do
    if c.full then
      for _, it in ipairs(c.items) do
        if not seen[it.key] then
          seen[it.key], full_keys[#full_keys + 1] = true, "@" .. it.key
        end
      end
    else
      md[#md + 1], short[#short + 1] = M.render(c.items), j
    end
  end
  if bib then
    md[#md + 1] = "::: {#refs}\n:::"
  end
  return md, short, full_keys
end
local function full_input(full_keys)
  return { "---", "nocite: |", "  " .. table.concat(full_keys, ", "), "---", "", "::: {#refs}", ":::" }
end

-- Has pandoc format these citations (as M.format would, the same arguments) in the background, so
-- that M.format takes what it made.
function M.prefetch(cits, refs, csl, bib)
  local md, _, full_keys = format_inputs(cits, bib)
  local inputs = {}
  if #md > 0 then
    inputs[#inputs + 1] = vim.split(table.concat(md, "\n\n"), "\n")
  end
  if #full_keys > 0 then
    inputs[#inputs + 1] = full_input(full_keys)
  end
  local started = 0
  for _, input in ipairs(inputs) do
    local key, refs_json, text = citeproc_input(input, refs, csl)
    if not made[key] then
      citeproc_start(key, refs_json, text, csl, false)
      started = started + 1
    end
  end
  return started
end

function M.format(cits, refs, csl, bib)
  local md, short, full_keys = format_inputs(cits, bib)
  local out = { texts = {}, bibliography = {} }
  if #md > 0 then
    local blocks = citeproc(vim.split(table.concat(md, "\n\n"), "\n"), refs, csl)
    local n = 0
    for _, block in ipairs(blocks) do
      if block.t == "Para" and n < #short then
        n = n + 1
        local cite = block.c[1]
        assert(cite and (cite.t == "Cite" or cite.t == "Note"), "pandoc didn't read a citation as one: " .. md[n])
        out.texts[short[n]] = pieces_of(block.c)
      end
    end
    assert(n == #short, "pandoc didn't format every citation")
    local _, list = entries_of(blocks)
    for _, inlines in ipairs(list) do
      out.bibliography[#out.bibliography + 1] = pieces_of(inlines)
    end
  end
  if #full_keys > 0 then -- (the references in full: a bibliography of theirs alone)
    local blocks = citeproc(full_input(full_keys), refs, csl)
    local by_key = entries_of(blocks, true)
    for j, c in ipairs(cits) do
      if c.full then
        local inlines = {}
        for k, it in ipairs(c.items) do
          local entry = assert(by_key[it.key], "pandoc didn't format the reference of @" .. it.key)
          if k > 1 then
            vim.list_extend(inlines, { { t = "Str", c = ";" }, { t = "Space" } })
          end
          if it.prefix ~= "" then
            vim.list_extend(inlines, { { t = "Str", c = it.prefix }, { t = "Space" } })
          end
          vim.list_extend(inlines, entry)
          if (it.suffix or "") ~= "" then
            inlines[#inlines + 1] = { t = "Str", c = it.suffix }
          end
        end
        out.texts[j] = pieces_of(inlines)
      end
    end
  end
  return out
end

return M
