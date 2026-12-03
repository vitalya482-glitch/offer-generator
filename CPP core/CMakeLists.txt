cmake_minimum_required(VERSION 3.20)

project(CalcMaker LANGUAGES CXX)

if(MSVC)
    set(CMAKE_MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>")
endif()

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)

file(GLOB CALC_MAKER_SOURCES CONFIGURE_DEPENDS
    "${CMAKE_CURRENT_SOURCE_DIR}/CalcMakerClasses/*.cpp"
)

add_executable(CalcMaker
    CalcMakerMain.cpp
    ${CALC_MAKER_SOURCES}
)

target_include_directories(CalcMaker PRIVATE
    "${CMAKE_CURRENT_SOURCE_DIR}"
    "${CMAKE_CURRENT_SOURCE_DIR}/CalcMakerClasses"
)

if(MSVC)
    target_compile_options(CalcMaker PRIVATE /utf-8)
endif()

if(MINGW)
    target_link_options(CalcMaker PRIVATE
        -static
        -static-libgcc
        -static-libstdc++
    )
endif()

set_target_properties(CalcMaker PROPERTIES
    OUTPUT_NAME "CalcMaker"
    RUNTIME_OUTPUT_DIRECTORY "${CMAKE_BINARY_DIR}/bin"
)

foreach(configuration DEBUG RELEASE RELWITHDEBINFO MINSIZEREL)
    set_target_properties(CalcMaker PROPERTIES
        "RUNTIME_OUTPUT_DIRECTORY_${configuration}" "${CMAKE_BINARY_DIR}/bin"
    )
endforeach()
