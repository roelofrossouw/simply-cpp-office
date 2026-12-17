// An older Word document's text (.doc, Word 97 to 2003, [MS-DOC]): a compound file whose
// WordDocument stream holds the FIB and the characters, and whose table stream (0Table or 1Table)
// holds the piece table (the Clx) saying where each run of characters is and how it's stored
// (cp1252 bytes or UTF-16LE). Paragraph marks become lines, table cells " | ", field codes are left
// out and their results kept.
#include "word_doc.h"

#include <algorithm>
#include <array>
#include <stdexcept>
#include <string_view>
#include <vector>

namespace sc::office::detail {
    namespace {
        std::uint16_t u16(const std::string_view bytes, const std::size_t at) {
            if (at + 2 > bytes.size()) throw std::runtime_error("Word: the .doc file is cut short");
            return static_cast<std::uint16_t>(static_cast<unsigned char>(bytes[at]) | static_cast<unsigned char>(bytes[at + 1]) << 8);
        }

        std::uint32_t u32(const std::string_view bytes, const std::size_t at) {
            if (at + 4 > bytes.size()) throw std::runtime_error("Word: the .doc file is cut short");
            std::uint32_t value = 0;
            for (int i = 3; i >= 0; --i) value = value << 8 | static_cast<unsigned char>(bytes[at + i]);
            return value;
        }

        // cp1252's 0x80-0x9F; the rest of it is Latin-1
        constexpr std::array<std::uint16_t, 32> cp1252{0x20AC, 0xFFFD, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160,
                                                       0x2039, 0x0152, 0xFFFD, 0x017D, 0xFFFD, 0xFFFD, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022,
                                                       0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0xFFFD, 0x017E, 0x0178};

        void put(std::string &out, const std::uint32_t c) {
            if (c < 0x80) {
                out += static_cast<char>(c);
            } else if (c < 0x800) {
                out += static_cast<char>(0xC0 | c >> 6);
                out += static_cast<char>(0x80 | (c & 0x3F));
            } else if (c < 0x10000) {
                out += static_cast<char>(0xE0 | c >> 12);
                out += static_cast<char>(0x80 | (c >> 6 & 0x3F));
                out += static_cast<char>(0x80 | (c & 0x3F));
            } else {
                out += static_cast<char>(0xF0 | c >> 18);
                out += static_cast<char>(0x80 | (c >> 12 & 0x3F));
                out += static_cast<char>(0x80 | (c >> 6 & 0x3F));
                out += static_cast<char>(0x80 | (c & 0x3F));
            }
        }

        struct piece {
            std::uint32_t cp_start, cp_end;
            std::size_t offset; // in WordDocument
            bool compressed;    // cp1252, a byte a character; else UTF-16LE
        };

        // The characters in [from, to), as code points
        std::vector<std::uint32_t> characters(const std::string_view document, const std::vector<piece> &pieces, const std::uint32_t from,
                                              const std::uint32_t to) {
            std::vector<std::uint32_t> out;
            for (const auto &each: pieces) {
                const auto start = std::max(from, each.cp_start), end = std::min(to, each.cp_end);
                for (auto cp = start; cp < end; ++cp) {
                    const auto index = cp - each.cp_start;
                    if (each.compressed) {
                        const auto at = each.offset + index;
                        if (at >= document.size()) return out;
                        const auto byte = static_cast<unsigned char>(document[at]);
                        out.push_back(byte >= 0x80 && byte < 0xA0 ? cp1252[byte - 0x80] : byte);
                    } else {
                        const auto at = each.offset + index * 2;
                        if (at + 2 > document.size()) return out;
                        std::uint32_t c = u16(document, at);
                        // a surrogate pair within the piece
                        if (c >= 0xD800 && c < 0xDC00 && cp + 1 < end && at + 4 <= document.size()) {
                            const std::uint32_t low = u16(document, at + 2);
                            if (low >= 0xDC00 && low < 0xE000) {
                                out.push_back(0x10000 + ((c - 0xD800) << 10) + (low - 0xDC00));
                                ++cp;
                                continue;
                            }
                        }
                        if (c >= 0xD800 && c < 0xE000) c = 0xFFFD;
                        out.push_back(c);
                    }
                }
            }
            return out;
        }

        // Characters as text: a paragraph mark (and line or page break) a new line, a cell mark " | "
        // (two in a row end the table's row), field codes left out (their results kept), special
        // characters (pictures, note references) dropped
        std::string text_of(const std::vector<std::uint32_t> &chars) {
            std::string out;
            int code_depth = 0;              // inside a field's code: between 0x13 and 0x14
            std::vector<bool> fields;        // per open field: whether its code is still being read
            bool after_cell = false;
            for (const auto c: chars) {
                if (c == 0x13) { // field begin
                    fields.push_back(true);
                    ++code_depth;
                    continue;
                }
                if (c == 0x14) { // field separator: the result follows
                    if (!fields.empty() && fields.back()) {
                        fields.back() = false;
                        --code_depth;
                    }
                    continue;
                }
                if (c == 0x15) { // field end
                    if (!fields.empty()) {
                        if (fields.back()) --code_depth;
                        fields.pop_back();
                    }
                    continue;
                }
                if (code_depth > 0) continue;
                if (c == 0x07) { // cell mark; a second one ends the row
                    if (after_cell) {
                        while (out.ends_with(" | ")) out.resize(out.size() - 3);
                        out += '\n';
                        after_cell = false;
                    } else {
                        out += " | ";
                        after_cell = true;
                    }
                    continue;
                }
                after_cell = false;
                if (c == 0x0D || c == 0x0B || c == 0x0C) out += '\n';
                else if (c == 0x09) out += '\t';
                else if (c == 0x1E) out += '-';  // non-breaking hyphen
                else if (c == 0xA0) out += ' ';
                else if (c < 0x20 || c == 0x1F) continue; // pictures, note references, optional hyphens
                else put(out, c);
            }
            // At most one blank line between paragraphs, no trailing spaces, none at the ends
            std::string tidy;
            std::size_t blank = 0;
            std::size_t from = 0;
            while (from <= out.size()) {
                auto to = out.find('\n', from);
                if (to == std::string::npos) to = out.size();
                std::string_view line{out.data() + from, to - from};
                while (!line.empty() && (line.back() == ' ' || line.back() == '\t')) line.remove_suffix(1);
                while (line.ends_with(" |")) {
                    line.remove_suffix(2);
                    while (!line.empty() && line.back() == ' ') line.remove_suffix(1);
                }
                if (line.empty()) {
                    ++blank;
                } else {
                    if (!tidy.empty()) tidy += blank ? "\n\n" : "\n";
                    tidy += line;
                    blank = 0;
                }
                from = to + 1;
            }
            return tidy;
        }
    }

    std::string doc_text(const archive::compound_file &doc, const word::text_options &options) {
        if (!doc.contains("WordDocument")) throw std::runtime_error("Word: not a Word document (no WordDocument stream)");
        const auto document = doc.read("WordDocument");
        if (u16(document, 0) != 0xA5EC) throw std::runtime_error("Word: not a Word document (its FIB is wrong)");
        if (u16(document, 2) < 0xC1) throw std::runtime_error("Word: a Word 6 or 95 document, older than Word 97");
        const auto flags = u16(document, 0x0A);
        if (flags & 0x0100) throw std::runtime_error("Word: the document is encrypted");
        const auto table_name = flags & 0x0200 ? "1Table" : "0Table";
        if (!doc.contains(table_name)) throw std::runtime_error(std::string{"Word: the document has no "} + table_name + " stream");
        const auto table = doc.read(table_name);

        // FibRgLw97 (from offset 64): the lengths of the text's parts, in characters
        const auto ccp = [&](const std::size_t at) { return u32(document, 64 + at); };
        const std::uint32_t text = ccp(12), footnotes = ccp(16), headers = ccp(20), macros = ccp(24), comments = ccp(28), endnotes = ccp(32);
        // FibRgFcLcb97 (from offset 154): fcClx and lcbClx are its 34th pair
        const auto clx_at = u32(document, 154 + 33 * 8), clx_size = u32(document, 154 + 33 * 8 + 4);
        if (static_cast<std::uint64_t>(clx_at) + clx_size > table.size()) throw std::runtime_error("Word: the piece table is cut short");
        const std::string_view clx{table.data() + clx_at, clx_size};

        // The Clx: formatting (Prc, 0x01) first, then the piece table (Pcdt, 0x02)
        std::size_t at = 0;
        while (at < clx.size() && clx[at] == 0x01) at += 3 + u16(clx, at + 1);
        if (at >= clx.size() || clx[at] != 0x02) throw std::runtime_error("Word: the document has no piece table");
        const auto plc_size = u32(clx, at + 1);
        const std::string_view plc = clx.substr(at + 5, std::min<std::size_t>(plc_size, clx.size() - at - 5));
        const std::size_t count = plc.size() >= 4 ? (plc.size() - 4) / 12 : 0;
        std::vector<piece> pieces;
        for (std::size_t i = 0; i < count; ++i) {
            const auto fc = u32(plc, (count + 1) * 4 + i * 8 + 2);
            const bool compressed = fc & 0x40000000;
            pieces.push_back({u32(plc, i * 4), u32(plc, (i + 1) * 4), compressed ? (fc & ~0x40000000u) / 2 : fc, compressed});
        }

        auto out = text_of(characters(document, pieces, 0, text));
        const auto add = [&](const std::uint32_t from, const std::uint32_t length) {
            if (!length) return;
            const auto part = text_of(characters(document, pieces, from, from + length));
            if (part.empty()) return;
            if (!out.empty()) out += "\n\n";
            out += part;
        };
        if (options.headers_footers) add(text + footnotes, headers);
        if (options.notes) {
            add(text, footnotes);
            add(text + footnotes + headers + macros + comments, endnotes);
        }
        return out;
    }
}
