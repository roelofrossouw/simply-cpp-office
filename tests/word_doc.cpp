// An older Word document's text (.doc): resource/survey.doc, which textutil wrote from HTML (a
// heading, paragraphs, a two-by-two table, cp1252 punctuation and a euro sign, 79 numbered lines),
// read from a file and from memory; and what isn't a Word document.
#include <sc/office/office.h>
#include <sc_test.h>

#include <filesystem>
#include <fstream>
#include <sstream>
#include <string>

namespace fs = std::filesystem;

namespace {
    const fs::path resource{SC_OFFICE_TEST_RESOURCE};

    std::string bytes_of(const fs::path &file) {
        std::ifstream in{file, std::ios::binary};
        std::ostringstream out;
        out << in.rdbuf();
        return out.str();
    }

    bool has(const std::string &text, const std::string &part) { return text.find(part) != std::string::npos; }
}

int main() {
    SECTION("A .doc's text: paragraphs as lines, a table's cells, characters beyond ASCII");
    const auto text = sc::office::word::text(resource / "survey.doc");
    {
        CHECK(text.starts_with("Risk Survey Report\n"));
        CHECK(has(text, "\nInsured: Example Trading (Pty) Ltd\n"));
        CHECK(has(text, "\nEML: 25%\n"));
        CHECK(has(text, "\nBuilding | Area\n"));
        CHECK(has(text, "\nMain store | 1 250 m²\n"));
        CHECK(has(text, "Price: €100 – “quoted”"));
        CHECK(has(text, "\nRequirement 1: Fire extinguishers to be serviced, Café area (1)\n"));
        CHECK(has(text, "\nRequirement 79: Fire extinguishers to be serviced, Café area (79)\n"));
        CHECK(text.ends_with("The end."));
        CHECK(!has(text, "\n\n\n")); // at most one blank line
        CHECK(!has(text, " |\n"));   // no cell mark left at a row's end
        CHECK(!has(text, "\r"));
    }

    SECTION("From memory: the same text");
    {
        CHECK_EQ(sc::office::word::text_from(bytes_of(resource / "survey.doc")), text);
        CHECK_EQ(sc::office::word::text(resource / "survey.doc", {.headers_footers = true, .notes = true}).substr(0, text.size()), text);
    }

    SECTION("Not a Word document");
    {
        CHECK_THROWS_AS((void) sc::office::word::text_from("plain text, neither a .docx nor a .doc"), std::runtime_error);
        auto cut = bytes_of(resource / "survey.doc");
        cut.resize(2048);
        CHECK_THROWS_AS((void) sc::office::word::text_from(cut), std::runtime_error);
    }

    TEST_SUMMARY();
}
