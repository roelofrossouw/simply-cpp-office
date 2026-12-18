cmake_minimum_required(VERSION 3.22)
set(SC_MODULE office)
project(simply-cpp-${SC_MODULE} HOMEPAGE_URL "https://github.com/roelofrossouw/simply-cpp-office" LANGUAGES CXX)
include(cmake/sc_bootstrap.cmake)

option(SC_OFFICE_BUILD_TESTS "Build simply-cpp-office tests" ${PROJECT_IS_TOP_LEVEL})

get_sc_version()
message(STATUS "SimplyCPP ${SC_MODULE} Version: ${SC_VERSION}")

find_or_install_package(sc-core simply-cpp-dev simply-cpp 4.0.0)
find_or_install_package(sc-geometry simply-cpp-geometry-dev simply-cpp-geometry 1.0.0)
# Office files are ZIP archives of XML (an older .doc a compound file): sc-archive opens and writes them, sc-xml reads the XML.
find_or_install_package(sc-archive simply-cpp-archive-dev simply-cpp-archive 4.1.0) # 4.1: compound files (.doc)
find_or_install_package(sc-xml simply-cpp-xml-dev simply-cpp-xml 1.0.0)

set(SOURCE_OBJECTS include/sc/office/office.h include/sc/office/excel_cell.h include/sc/office/excel_iterator.h include/sc/office/excel_style.h include/sc/office/csv_cell.h include/sc/office/csv_row.h)
set(SOURCE_LIBRARIES)
set(SOURCE_LINK_LIBRARIES)

add_sc_object(office SOURCES src/word_text.cpp src/word_doc.cpp src/word_doc.h # word::text() beside word::images()
        LINK_LIBRARIES sc::sc-core sc::sc-geometry sc::sc-archive sc::sc-xml
        PUBLIC_LINK_LIBRARIES sc::sc-core sc::sc-geometry sc::sc-archive sc::sc-xml)
# Excel: its cells, sheets and workbooks, then reading and writing them.
add_sc_object(excel_address)
add_sc_object(excel_range)
add_sc_object(excel_style LINK_LIBRARIES sc::sc-core sc::sc-geometry)
add_sc_object(excel_row)
add_sc_object(excel_sheet)
add_sc_object(excel_workbook SOURCES src/excel_sheet_names.h LINK_LIBRARIES sc::sc-core sc::sc-geometry)
add_sc_object(excel SOURCES src/excel_sheet_names.h LINK_LIBRARIES sc::sc-core sc::sc-geometry sc::sc-archive sc::sc-xml)
# CSV: a sheet of values with the same access as Excel's, then reading and writing it.
add_sc_object(csv_sheet)
add_sc_object(csv)

add_sc_libraries(DESCRIPTION "simply-cpp Office documents")
target_compile_features(sc-office PUBLIC cxx_std_20)
target_compile_features(sc-office-shared PUBLIC cxx_std_20)

install_sc_module(PATH_VARS CMAKE_INSTALL_INCLUDEDIR)
install(FILES cmake/SimplyCppFunctions.cmake cmake/sc_bootstrap.cmake
        DESTINATION ${CMAKE_INSTALL_LIBDIR}/cmake/sc-office
        COMPONENT development)

if (SC_OFFICE_BUILD_TESTS)
    enable_testing()
    add_subdirectory(tests sc-office-test)
endif ()

add_sc_example(sc-office-word-demo)
add_sc_example(sc-office-excel-demo)

package_sc_module(DEV_DEPENDS "simply-cpp-dev (>= 4.0.0~)" "simply-cpp-geometry-dev (>= 1.0.0~)" "simply-cpp-archive-dev (>= 4.1.0~)" "simply-cpp-xml-dev (>= 1.0.0~)")
