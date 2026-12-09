{
  "targets": [
    {
      "target_name": "genoffice_continuity",
      "sources": ["src/continuity_camera.mm"],
      "xcode_settings": {
        "CLANG_ENABLE_OBJC_ARC": "YES",
        "MACOSX_DEPLOYMENT_TARGET": "11.0",
        "OTHER_CFLAGS": ["-fobjc-arc"]
      },
      "link_settings": { "libraries": ["-framework Cocoa"] }
    }
  ]
}
