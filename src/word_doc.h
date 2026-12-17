#pragma once

#include <sc/archive/archive_compound.h>
#include <sc/office/office.h>

#include <string>

namespace sc::office::detail {
    // An older Word document's (.doc, Word 97 to 2003) text, as word::text() gives a .docx's: a line
    // per paragraph, a table a row per line with its cells separated by " | ", field codes left out.
    // Throws std::runtime_error for a compound file that isn't one, or is encrypted or older.
    std::string doc_text(const archive::compound_file &doc, const word::text_options &options);
}
