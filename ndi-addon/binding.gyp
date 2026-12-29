{
  "variables": {
    "ndi_sdk_dir%": "<!(node -p \"process.env.ANCHORCAST_NDI_SDK || '/Library/NDI SDK for Apple'\")"
  },
  "targets": [
    {
      "target_name": "ndi_sender",
      "sources": [ "src/ndi_sender.cc" ],
      "include_dirs": [
        "<!@(node -p \"require('node-addon-api').include\")"
      ],
      "dependencies": [ "<!(node -p \"require('node-addon-api').gyp\")" ],
      "defines": [ "NAPI_CPP_EXCEPTIONS" ],
      "cflags!": [ "-fno-exceptions" ],
      "cflags_cc!": [ "-fno-exceptions" ],
      "conditions": [
        ["OS=='win'", {
          "include_dirs": [ "C:/Program Files/NDI/NDI 6 SDK/Include" ],
          "libraries": [
            "C:/Program Files/NDI/NDI 6 SDK/Lib/x64/Processing.NDI.Lib.x64.lib"
          ],
          "msvs_settings": {
            "VCCLCompilerTool": {
              "ExceptionHandling": 1,
              "AdditionalOptions": [ "/std:c++17" ]
            }
          },
          "copies": [
            {
              "destination": "<(PRODUCT_DIR)",
              "files": [
                "C:/Program Files/NDI/NDI 6 SDK/Bin/x64/Processing.NDI.Lib.x64.dll"
              ]
            }
          ]
        }],
        ["OS=='mac'", {
          "include_dirs": [ "<(ndi_sdk_dir)/include" ],
          "libraries": [ "<(ndi_sdk_dir)/lib/macOS/libndi.dylib" ],
          "xcode_settings": {
            "CLANG_CXX_LANGUAGE_STANDARD": "c++17",
            "CLANG_CXX_LIBRARY": "libc++",
            "GCC_ENABLE_CPP_EXCEPTIONS": "YES",
            "LD_RUNPATH_SEARCH_PATHS": [ "@loader_path" ]
          },
          "copies": [
            {
              "destination": "<(PRODUCT_DIR)",
              "files": [ "<(ndi_sdk_dir)/lib/macOS/libndi.dylib" ]
            }
          ]
        }]
      ]
    }
  ]
}
