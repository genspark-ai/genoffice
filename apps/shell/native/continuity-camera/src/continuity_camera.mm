// Continuity Camera import for the GenOffice shell.
//
// AppKit's "Import from iPhone or iPad" menu item is populated by the system
// when the item carries NSMenuItemImportFromDeviceIdentifier and an object in
// the responder chain returns itself from -validRequestorForSendType:returnType:
// for image types. The system then runs the capture UI on the nearby iPhone and
// hands the result back through -readSelectionFromPasteboard: as PNG (photo,
// sketch) or PDF (scanned document).
//
// This module owns both halves plus the one Electron cannot express: an
// NSMenuItem identifier. Electron builds its NSMenus in Objective-C, so the
// item has to be injected before the menu is installed — AppKit only fills the
// submenu for items that were present when the menu bar was set.

#include <node_api.h>
#import <Cocoa/Cocoa.h>
#import <objc/runtime.h>

static napi_threadsafe_function g_tsfn = nullptr;
static NSView *g_fallback_requestor = nil;
static NSString *g_file_menu_label = nil;
static NSString *g_import_title = nil;
static NSMutableSet<NSWindow *> *g_overlaid_windows = nil;
static BOOL g_swizzled = NO;

static void SendJson(const char *json) {
  if (!g_tsfn || !json) return;
  char *copy = strdup(json);
  if (!copy) return;
  if (napi_call_threadsafe_function(g_tsfn, copy, napi_tsfn_nonblocking) != napi_ok) free(copy);
}

static void SendPng(NSData *png) {
  if (!png) return;
  NSString *json = [NSString stringWithFormat:@"{\"kind\":\"png\",\"data\":\"%@\"}",
                                              [png base64EncodedStringWithOptions:0]];
  SendJson(json.UTF8String);
}

static void SendPdf(NSData *pdf) {
  if (!pdf) return;
  NSString *json = [NSString stringWithFormat:@"{\"kind\":\"pdf\",\"data\":\"%@\"}",
                                              [pdf base64EncodedStringWithOptions:0]];
  SendJson(json.UTF8String);
}

/** PNG bytes for an image, or nil when it cannot be rasterised. */
static NSData *PngDataForImage(NSImage *image) {
  if (!image) return nil;
  CGImageRef cg = [image CGImageForProposedRect:NULL context:nil hints:nil];
  if (!cg) return nil;
  NSBitmapImageRep *rep = [[NSBitmapImageRep alloc] initWithCGImage:cg];
  return [rep representationUsingType:NSBitmapImageFileTypePNG properties:@{}];
}

@interface GOContinuityRequestor : NSView <NSServicesMenuRequestor>
@end

@implementation GOContinuityRequestor

/** The overlay must never eat clicks from the editor underneath. */
- (NSView *)hitTest:(NSPoint)point {
  return nil;
}

- (id)validRequestorForSendType:(NSPasteboardType)sendType
                     returnType:(NSPasteboardType)returnType {
  if (returnType && ([[NSImage imageTypes] containsObject:returnType] ||
                     [returnType isEqualToString:NSPasteboardTypePDF])) {
    return self;
  }
  return [super validRequestorForSendType:sendType returnType:returnType];
}

- (BOOL)readSelectionFromPasteboard:(NSPasteboard *)pb {
  // 1. Ordinary image data (TIFF/PNG/JPEG/HEIC), the documented path.
  NSImage *image = [[NSImage alloc] initWithPasteboard:pb];
  if (image) {
    NSData *png = PngDataForImage(image);
    if (png) { SendPng(png); return YES; }
  }
  // 2. Scanned documents arrive as PDF.
  NSData *pdf = [pb dataForType:NSPasteboardTypePDF];
  if (pdf) { SendPdf(pdf); return YES; }
  // 3. A file URL instead of inline data.
  NSArray *urls = [pb readObjectsForClasses:@[[NSURL class]]
                                   options:@{NSPasteboardURLReadingFileURLsOnlyKey: @YES}];
  for (NSURL *url in urls) {
    NSImage *fromFile = [[NSImage alloc] initWithContentsOfURL:url];
    NSData *png = PngDataForImage(fromFile);
    if (png) { SendPng(png); return YES; }
  }
  // 4. A file promise, delivered asynchronously.
  NSArray *receivers = [pb readObjectsForClasses:@[[NSFilePromiseReceiver class]] options:@{}];
  if (receivers.count > 0) {
    NSFilePromiseReceiver *receiver = receivers.firstObject;
    NSURL *destination = [NSURL fileURLWithPath:NSTemporaryDirectory() isDirectory:YES];
    [receiver receivePromisedFilesAtDestination:destination
                                        options:@{}
                                 operationQueue:[NSOperationQueue mainQueue]
                                         reader:^(NSURL *fileURL, NSError *error) {
      if (!fileURL) return;
      NSImage *received = [[NSImage alloc] initWithContentsOfURL:fileURL];
      NSData *png = PngDataForImage(received);
      if (png) SendPng(png);
    }];
    return YES;
  }
  return NO;
}

@end

static GOContinuityRequestor *OverlayForWindow(NSWindow *window) {
  if (!window.contentView) return nil;
  if (!g_overlaid_windows) g_overlaid_windows = [NSMutableSet set];
  for (NSView *view in window.contentView.subviews) {
    if ([view isKindOfClass:[GOContinuityRequestor class]]) return (GOContinuityRequestor *)view;
  }
  GOContinuityRequestor *overlay = [[GOContinuityRequestor alloc] initWithFrame:window.contentView.bounds];
  overlay.autoresizingMask = NSViewWidthSizable | NSViewHeightSizable;
  [window.contentView addSubview:overlay positioned:NSWindowAbove relativeTo:nil];
  [g_overlaid_windows addObject:window];
  return overlay;
}

static NSString *ImportItemTitle(void) {
  // AppKit replaces this title with its own localized wording whenever it can
  // localize the bundle; the shell supplies the same wording it uses for the
  // renderer-drawn menus so the item reads right when it cannot.
  return g_import_title.length > 0 ? g_import_title : @"Import from iPhone or iPad";
}

/**
 * Re-title the injected item once AppKit has had its say. AppKit resolves its
 * own wording for this item from the app bundle's localizations, and an
 * Electron bundle ships none — so the bar shows Apple's English wording (or,
 * while the menu is closed, its "unlocalized" marker) no matter which language
 * the editors are in. The shell supplies the label its own menus use, so the
 * entry follows the UI language like every other item.
 */
static void RepairImportTitle(void) {
  NSMenu *mainMenu = [NSApp mainMenu];
  if (!mainMenu) return;
  for (NSMenuItem *top in mainMenu.itemArray) {
    for (NSMenuItem *item in top.submenu.itemArray) {
      if (![item.identifier isEqualToString:NSMenuItemImportFromDeviceIdentifier]) continue;
      if (!g_import_title.length) continue;
      item.title = g_import_title;
    }
  }
}

static BOOL MenuHasImportItem(NSMenu *menu) {
  for (NSMenuItem *item in menu.itemArray) {
    if ([item.identifier isEqualToString:NSMenuItemImportFromDeviceIdentifier]) return YES;
  }
  return NO;
}

static void InjectIntoFileMenu(NSMenu *mainMenu) {
  if (!mainMenu) return;
  NSMenu *target = nil;
  for (NSMenuItem *top in mainMenu.itemArray) {
    if (!top.submenu) continue;
    if (g_file_menu_label && ([top.title isEqualToString:g_file_menu_label] ||
                              [top.submenu.title isEqualToString:g_file_menu_label])) {
      target = top.submenu;
      break;
    }
  }
  // Language-independent fallback: the File menu is the one holding Close.
  if (!target) {
    for (NSMenuItem *top in mainMenu.itemArray) {
      for (NSMenuItem *item in top.submenu.itemArray) {
        if (item.action == @selector(performClose:)) { target = top.submenu; break; }
      }
      if (target) break;
    }
  }
  // Last resort: the File menu follows the application menu on macOS.
  if (!target) {
    for (NSInteger i = 1; i < (NSInteger)mainMenu.numberOfItems; i++) {
      NSMenuItem *top = [mainMenu itemAtIndex:i];
      if (top.submenu && ![top.submenu.title isEqualToString:@""]) { target = top.submenu; break; }
    }
  }
  if (!target || MenuHasImportItem(target)) return;

  NSMenuItem *item = [[NSMenuItem alloc] initWithTitle:ImportItemTitle() action:nil keyEquivalent:@""];
  item.identifier = NSMenuItemImportFromDeviceIdentifier;
  [target addItem:item];
  fprintf(stderr, "[continuity] menu item injected into \"%s\"\n", target.title.UTF8String);
}

static void SwizzledSetMainMenu(NSApplication *self, SEL _cmd, NSMenu *menu) {
  InjectIntoFileMenu(menu);
  IMP original = class_getMethodImplementation([NSApplication class], @selector(go_original_setMainMenu:));
  ((void (*)(id, SEL, NSMenu *))original)(self, @selector(go_original_setMainMenu:), menu);
}

static id SwizzledValidRequestor(NSWindow *self, SEL _cmd,
                                 NSPasteboardType sendType, NSPasteboardType returnType) {
  if (returnType && ([[NSImage imageTypes] containsObject:returnType] ||
                     [returnType isEqualToString:NSPasteboardTypePDF])) {
    if (!g_fallback_requestor) g_fallback_requestor = [[GOContinuityRequestor alloc] initWithFrame:NSZeroRect];
    return g_fallback_requestor;
  }
  IMP original = class_getMethodImplementation([NSWindow class], @selector(go_original_validRequestorForSendType:returnType:));
  return ((id (*)(id, SEL, NSPasteboardType, NSPasteboardType))original)(
      self, @selector(go_original_validRequestorForSendType:returnType:), sendType, returnType);
}

static void InstallSwizzles(void) {
  if (g_swizzled) return;
  g_swizzled = YES;

  // AppKit resolves the system wording for the import item while the menu
  // opens; the repair therefore runs on the tracking notification, after it.
  [[NSNotificationCenter defaultCenter] addObserverForName:NSMenuDidBeginTrackingNotification
                                                   object:nil
                                                    queue:[NSOperationQueue mainQueue]
                                               usingBlock:^(__unused NSNotification *note) {
                                                 RepairImportTitle();
                                               }];

  SEL setMenuSel = @selector(setMainMenu:);
  Method setMenu = class_getInstanceMethod([NSApplication class], setMenuSel);
  if (setMenu && !class_getInstanceMethod([NSApplication class], @selector(go_original_setMainMenu:))) {
    class_addMethod([NSApplication class], @selector(go_original_setMainMenu:),
                    method_getImplementation(setMenu), method_getTypeEncoding(setMenu));
    method_setImplementation(setMenu, (IMP)SwizzledSetMainMenu);
  }

  SEL requestSel = @selector(validRequestorForSendType:returnType:);
  Method request = class_getInstanceMethod([NSWindow class], requestSel);
  if (request && !class_getInstanceMethod([NSWindow class], @selector(go_original_validRequestorForSendType:returnType:))) {
    class_addMethod([NSWindow class], @selector(go_original_validRequestorForSendType:returnType:),
                    method_getImplementation(request), method_getTypeEncoding(request));
    method_setImplementation(request, (IMP)SwizzledValidRequestor);
  }
}

static NSMenuItem *FindImportItem(void) {
  NSMenu *mainMenu = NSApp.mainMenu;
  for (NSMenuItem *top in mainMenu.itemArray) {
    for (NSMenuItem *item in top.submenu.itemArray) {
      if ([item.identifier isEqualToString:NSMenuItemImportFromDeviceIdentifier]) return item;
    }
  }
  return nil;
}

static void CallJs(napi_env env, napi_value js_cb, void *context, void *data) {
  if (env == nullptr || js_cb == nullptr) { free(data); return; }
  napi_value undefined, arg;
  napi_get_undefined(env, &undefined);
  napi_create_string_utf8(env, (const char *)data, NAPI_AUTO_LENGTH, &arg);
  napi_call_function(env, undefined, js_cb, 1, &arg, nullptr);
  free(data);
}

// ---- N-API ----

static napi_value Enable(napi_env env, napi_callback_info info) {
  size_t argc = 1;
  napi_value argv[1];
  napi_get_cb_info(env, info, &argc, argv, nullptr, nullptr);
  InstallSwizzles();
  if (argc > 0) {
    napi_value name;
    napi_create_string_utf8(env, "genoffice-continuity", NAPI_AUTO_LENGTH, &name);
    if (g_tsfn) napi_release_threadsafe_function(g_tsfn, napi_tsfn_release);
    napi_create_threadsafe_function(env, argv[0], nullptr, name, 0, 1, nullptr, nullptr, nullptr,
                                    CallJs, &g_tsfn);
  }
  return nullptr;
}

static napi_value SetFileMenuLabel(napi_env env, napi_callback_info info) {
  size_t argc = 1;
  napi_value argv[1];
  napi_get_cb_info(env, info, &argc, argv, nullptr, nullptr);
  char label[256] = {0};
  if (argc > 0) napi_get_value_string_utf8(env, argv[0], label, sizeof(label), nullptr);
  g_file_menu_label = [NSString stringWithUTF8String:label];
  return nullptr;
}

static napi_value SetImportMenuLabel(napi_env env, napi_callback_info info) {
  size_t argc = 1;
  napi_value argv[1];
  napi_get_cb_info(env, info, &argc, argv, nullptr, nullptr);
  char label[256] = {0};
  if (argc > 0) napi_get_value_string_utf8(env, argv[0], label, sizeof(label), nullptr);
  g_import_title = [NSString stringWithUTF8String:label];
  return nullptr;
}

static napi_value ShowImportMenu(napi_env env, napi_callback_info info) {
  NSMenuItem *item = FindImportItem();
  NSWindow *window = NSApp.keyWindow ?: NSApp.mainWindow ?: NSApp.windows.firstObject;
  fprintf(stderr, "[continuity] showImportMenu item=%p submenu=%p window=%p\n", item, item.submenu, window);
  if (!item || !item.submenu || !window) return nullptr;
  [NSApp activateIgnoringOtherApps:YES];
  NSView *anchor = OverlayForWindow(window) ?: window.contentView;
  NSPoint windowPoint = [window mouseLocationOutsideOfEventStream];
  NSPoint point = [anchor convertPoint:windowPoint fromView:nil];
  [item.submenu popUpMenuPositioningItem:nil atLocation:point inView:anchor];
  return nullptr;
}

static napi_value Init(napi_env env, napi_value exports) {
  napi_value fn;
  napi_create_function(env, "enable", NAPI_AUTO_LENGTH, Enable, nullptr, &fn);
  napi_set_named_property(env, exports, "enable", fn);
  napi_create_function(env, "setFileMenuLabel", NAPI_AUTO_LENGTH, SetFileMenuLabel, nullptr, &fn);
  napi_set_named_property(env, exports, "setFileMenuLabel", fn);
  napi_create_function(env, "setImportMenuLabel", NAPI_AUTO_LENGTH, SetImportMenuLabel, nullptr,
                       &fn);
  napi_set_named_property(env, exports, "setImportMenuLabel", fn);
  napi_create_function(env, "showImportMenu", NAPI_AUTO_LENGTH, ShowImportMenu, nullptr, &fn);
  napi_set_named_property(env, exports, "showImportMenu", fn);
  return exports;
}

NAPI_MODULE(NODE_GYP_MODULE_NAME, Init)
