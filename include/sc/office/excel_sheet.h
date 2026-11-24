#pragma once

#include <sc/office/excel_address.h>
#include <sc/office/excel_range.h>
#include <sc/office/excel_row.h>

#include <sc/geometry/distance.h>

#include <cstddef>
#include <map>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <vector>
#include <utility>

// Excel (sc-office): a sheet, holding the rows that have cells, its columns' widths, its rows'
// heights, which columns and rows are hidden, its merged cells, its frozen panes and its
// AutoFilter.
namespace sc::office::excel {
    // A sheet: the rows that have cells, in order.
    class sheet {
    public:
        explicit sheet(std::string name) : name_(std::move(name)) {}

        [[nodiscard]] const std::string &name() const { return name_; }

        [[nodiscard]] bool contains(address where) const;
        // The cell; std::out_of_range when there's none.
        [[nodiscard]] const cell &at(address where) const;
        [[nodiscard]] cell &at(address where);
        // The cell, added (empty) when there's none, as std::map does. Throws std::out_of_range
        // beyond XFD1048576. On a const sheet it's at().
        cell &operator[](address where);
        [[nodiscard]] const cell &operator[](const address where) const { return at(where); }
        // Removes the cell, and its row when that was its last: 1, or 0 when there's none (as
        // std::map does).
        std::size_t erase(address where);

        // A column's width in characters (so many "0"s in the default font, as Excel shows it); none:
        // Excel's default (8.43). By number from 0, or letters: width("B").
        [[nodiscard]] std::optional<double> width(std::size_t column) const;
        [[nodiscard]] std::optional<double> width(const std::string_view column) const { return width(column_index(column)); }
        // Sets a column's width in characters, from 0 to 255; std::nullopt gives it Excel's default.
        // Throws std::out_of_range beyond column XFD or 255 characters.
        void width(std::size_t column, std::optional<double> characters);
        void width(const std::string_view column, const std::optional<double> characters) { width(column_index(column), characters); }
        // The columns given a width, by number.
        [[nodiscard]] const std::map<std::size_t, double> &widths() const { return widths_; }

        // Whether a column is hidden. By number from 0, or letters: hidden_column("B").
        [[nodiscard]] bool hidden_column(const std::size_t column) const { return hidden_columns_.contains(column); }
        [[nodiscard]] bool hidden_column(const std::string_view column) const { return hidden_column(column_index(column)); }
        // Hides a column, or shows it again (it keeps its width). Throws std::out_of_range beyond XFD.
        void hidden_column(std::size_t column, bool hide);
        void hidden_column(const std::string_view column, const bool hide) { hidden_column(column_index(column), hide); }
        // The hidden columns, by number.
        [[nodiscard]] const std::set<std::size_t> &hidden_columns() const { return hidden_columns_; }

        // Whether a row is hidden, by number from 0.
        [[nodiscard]] bool hidden_row(const std::size_t row) const { return hidden_rows_.contains(row); }
        // Hides a row, or shows it again (it keeps its height and cells). A hidden row with no cells
        // is kept. Throws std::out_of_range beyond row 1048576.
        void hidden_row(std::size_t row, bool hide);
        // The hidden rows, by number.
        [[nodiscard]] const std::set<std::size_t> &hidden_rows() const { return hidden_rows_; }

        // A row's height, in points (a plain number is points: Excel's unit); none: Excel's default
        // (15 for Calibri 11, more when the text needs it). By number from 0.
        [[nodiscard]] std::optional<sc::distance> height(std::size_t row) const;
        // Sets a row's height, from 0 to 409 points (0 hides it); std::nullopt gives it Excel's
        // default. A row with a height and no cells is kept. Throws std::out_of_range beyond row
        // 1048576 or 409 points.
        void height(std::size_t row, std::optional<sc::distance> points);
        // The rows given a height, by number.
        [[nodiscard]] const std::map<std::size_t, sc::distance> &heights() const { return heights_; }

        // Merges the cells of a range into one, shown as its top left cell (the others keep what
        // they hold, as Excel keeps it hidden): merge("A1:D1"). Throws std::invalid_argument for one
        // cell, or one that overlaps a merge already there; std::out_of_range beyond XFD1048576.
        void merge(const range &cells);
        // Undoes the merge of exactly that range: 1, or 0 when there's none (as std::map's erase).
        std::size_t unmerge(const range &cells);
        // The merged ranges, in the order they were merged (or read).
        [[nodiscard]] const std::vector<range> &merged() const { return merged_; }

        // Freezes the rows above the cell and the columns left of it, as Excel's Freeze Panes does
        // there: freeze("B2") keeps row 1 and column A in view, freeze("A2") row 1 only, freeze("B1")
        // column A only. freeze("A1") freezes nothing: it unfreezes. Throws std::out_of_range beyond
        // XFD1048576.
        void freeze(address top_left);
        void unfreeze() { frozen_.reset(); }
        // The cell the panes are frozen at; none when they aren't.
        [[nodiscard]] const std::optional<address> &frozen() const { return frozen_; }

        // Gives a range Excel's AutoFilter: drop-down buttons on its first row, to filter and sort
        // the rows under it: filter("A1:F20"). std::nullopt takes it away. A sheet has one at most.
        // Throws std::out_of_range beyond XFD1048576.
        void filter(const std::optional<range> &cells);
        // The range with the AutoFilter; none when there's none.
        [[nodiscard]] const std::optional<range> &filtered() const { return filtered_; }

        [[nodiscard]] auto begin() { return detail::values_iterator{rows_.begin()}; }
        [[nodiscard]] auto end() { return detail::values_iterator{rows_.end()}; }
        [[nodiscard]] auto begin() const { return detail::values_iterator{rows_.cbegin()}; }
        [[nodiscard]] auto end() const { return detail::values_iterator{rows_.cend()}; }
        // The number of rows that have cells.
        [[nodiscard]] std::size_t size() const { return rows_.size(); }
        [[nodiscard]] bool empty() const { return rows_.empty(); }

    private:
        std::string name_;
        std::map<std::size_t, row> rows_;
        std::map<std::size_t, double> widths_;
        std::map<std::size_t, sc::distance> heights_;
        std::vector<range> merged_;
        std::set<std::size_t> hidden_columns_;
        std::set<std::size_t> hidden_rows_;
        std::optional<address> frozen_;
        std::optional<range> filtered_;
    };
}
