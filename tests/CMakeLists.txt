set(SC_TEST_LINK_LIBRARIES sc-office)

add_sc_test(word LABELS unit)
add_sc_test(word_doc LABELS unit)
target_compile_definitions(test-word_doc PRIVATE SC_OFFICE_TEST_RESOURCE="${CMAKE_CURRENT_SOURCE_DIR}/resource")
add_sc_test(excel LABELS unit)
add_sc_test(csv LABELS unit)
