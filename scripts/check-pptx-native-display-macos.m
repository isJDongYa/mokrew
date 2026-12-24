/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
#import <AppKit/AppKit.h>
#import <CoreGraphics/CoreGraphics.h>
#include <poll.h>
#include <unistd.h>

@protocol DisplayMode
- (id)initWithWidth:(unsigned int)width height:(unsigned int)height refreshRate:(double)refresh;
@end
@protocol TransientDisplay
- (id)initWithDescriptor:(id)descriptor;
- (BOOL)applySettings:(id)settings;
- (CGDirectDisplayID)displayID;
@end

static void report(CGDirectDisplayID target) {
  NSMutableArray *list = [NSMutableArray array];
  for (NSScreen *screen in NSScreen.screens) {
    CGDirectDisplayID sid = [screen.deviceDescription[@"NSScreenNumber"] unsignedIntValue];
    CGRect bounds = CGDisplayBounds(sid);
    [list addObject:@{@"id": @(sid), @"name": screen.localizedName, @"scale": @(screen.backingScaleFactor),
      @"x": @(bounds.origin.x), @"y": @(bounds.origin.y), @"width": @(bounds.size.width), @"height": @(bounds.size.height)}];
  }
  NSDictionary *report = @{@"display": @(target), @"screens": list};
  NSData *data = [NSJSONSerialization dataWithJSONObject:report options:0 error:nil];
  puts([[NSString alloc] initWithData:data encoding:NSUTF8StringEncoding].UTF8String);
  fflush(stdout);
}

int main(int argc, const char *argv[]) {
  @autoreleasepool {
    if (argc != 2) return 2;
    if (!strcmp(argv[1], "state")) { report(0); return 0; }
    BOOL labels = !strcmp(argv[1], "labels");
    BOOL cards = labels || !strcmp(argv[1], "cards");
    if (!cards && strcmp(argv[1], "1x")) return 2;
    Class descriptorClass = NSClassFromString(@"CGVirtualDisplayDescriptor");
    Class displayClass = NSClassFromString(@"CGVirtualDisplay");
    Class modeClass = NSClassFromString(@"CGVirtualDisplayMode");
    Class settingsClass = NSClassFromString(@"CGVirtualDisplaySettings");
    if (!descriptorClass || !displayClass || !modeClass || !settingsClass) return 3;
    unsigned int width = 1600, height = 1000;
    id descriptor = [descriptorClass new];
    [descriptor setValue:@"Mokrew QA display" forKey:@"name"];
    [descriptor setValue:@(0x1B1C) forKey:@"vendorID"];
    [descriptor setValue:@(2201) forKey:@"productID"];
    [descriptor setValue:@(getpid()) forKey:@"serialNum"];
    if ([descriptor respondsToSelector:NSSelectorFromString(@"setSerialNumber:")]) {
      [descriptor setValue:@(getpid()) forKey:@"serialNumber"];
    }
    [descriptor setValue:@(width) forKey:@"maxPixelsWide"];
    [descriptor setValue:@(height) forKey:@"maxPixelsHigh"];
    [descriptor setValue:dispatch_get_main_queue() forKey:@"queue"];
    [descriptor setValue:[NSValue valueWithSize:NSMakeSize(406, 254)] forKey:@"sizeInMillimeters"];
    [descriptor setValue:[NSValue valueWithPoint:NSMakePoint(.313, .329)] forKey:@"whitePoint"];
    [descriptor setValue:[NSValue valueWithPoint:NSMakePoint(.640, .330)] forKey:@"redPrimary"];
    [descriptor setValue:[NSValue valueWithPoint:NSMakePoint(.300, .600)] forKey:@"greenPrimary"];
    [descriptor setValue:[NSValue valueWithPoint:NSMakePoint(.150, .060)] forKey:@"bluePrimary"];
    __attribute__((objc_precise_lifetime)) id<TransientDisplay> display = [(id<TransientDisplay>)[displayClass alloc] initWithDescriptor:descriptor];
    if (!display) { fprintf(stderr,"WindowServer did not create the test screen\n"); return 4; }
    id<DisplayMode> mode = [(id<DisplayMode>)[modeClass alloc] initWithWidth:width height:height refreshRate:60];
    id settings = [settingsClass new];
    [settings setValue:@(NO) forKey:@"hiDPI"];
    [settings setValue:@[mode] forKey:@"modes"];
    if (![display applySettings:settings]) { fprintf(stderr,"WindowServer did not apply the test screen mode\n"); return 5; }
    CGDirectDisplayID id = display.displayID;
    if (id == CGMainDisplayID() || CGDisplayIsInMirrorSet(id)) return 6;
    CGRect primary = CGDisplayBounds(CGMainDisplayID());
    CGDisplayConfigRef configuration;
    if (CGBeginDisplayConfiguration(&configuration) == kCGErrorSuccess) {
      if (CGConfigureDisplayOrigin(configuration, id, CGRectGetMaxX(primary), CGRectGetMinY(primary)) == kCGErrorSuccess)
        CGCompleteDisplayConfiguration(configuration, kCGConfigureForSession);
      else CGCancelDisplayConfiguration(configuration);
    }
    CFRunLoopRunInMode(kCFRunLoopDefaultMode, .25, false);
    __attribute__((objc_precise_lifetime)) NSWindow *testCard = nil;
    NSView *pulse = nil;
    if (cards) {
      [NSApplication sharedApplication];
      NSScreen *target = nil;
      for (NSScreen *screen in NSScreen.screens)
        if ([screen.deviceDescription[@"NSScreenNumber"] unsignedIntValue] == id) target = screen;
      if (!target || target.frame.origin.x < CGRectGetMaxX(primary) || CGDisplayIsInMirrorSet(id)) return 7;
      testCard = [[NSWindow alloc] initWithContentRect:target.frame styleMask:NSWindowStyleMaskBorderless
        backing:NSBackingStoreBuffered defer:NO];
      testCard.releasedWhenClosed = NO;
      testCard.level = NSScreenSaverWindowLevel;
      testCard.title = @"Mokrew QA display marker";
      testCard.backgroundColor = [NSColor colorWithSRGBRed:.08 green:.64 blue:.25 alpha:1];
      testCard.collectionBehavior = NSWindowCollectionBehaviorCanJoinAllSpaces | NSWindowCollectionBehaviorStationary;
      NSView *blue = [[NSView alloc] initWithFrame:NSMakeRect(width/2,0,width/2,height)];
      blue.wantsLayer = YES;
      blue.layer.backgroundColor = [NSColor colorWithSRGBRed:.08 green:.27 blue:.85 alpha:1].CGColor;
      [testCard.contentView addSubview:blue];
      if (labels) {
        for (NSUInteger i=0; i<2; i++) {
          NSTextField *label = [NSTextField labelWithString:i ? @"BLUE CHANNEL" : @"GREEN CHANNEL"];
          label.font = [NSFont boldSystemFontOfSize:54];
          label.textColor = NSColor.whiteColor;
          label.frame = NSMakeRect(80 + i*width/2,height-92,640,72);
          [testCard.contentView addSubview:label];
        }
      }
      pulse = [[NSView alloc] initWithFrame:NSMakeRect(80,80,60,60)];
      pulse.wantsLayer = YES;
      pulse.layer.backgroundColor = NSColor.whiteColor.CGColor;
      [testCard.contentView addSubview:pulse];
      [testCard orderFrontRegardless];
      CFRunLoopRunInMode(kCFRunLoopDefaultMode,.4,false);
      if (testCard.screen != target || !testCard.isVisible || !NSEqualRects(testCard.frame,target.frame)) return 8;
    }
    report(id);
    struct pollfd stop = { STDIN_FILENO, POLLIN | POLLHUP, 0 };
    NSTimeInterval deadline = NSProcessInfo.processInfo.systemUptime + 180;
    while (NSProcessInfo.processInfo.systemUptime < deadline) {
      if (poll(&stop, 1, 30) > 0) break;
      if (pulse) {
        if (CGDisplayIsInMirrorSet(id) || CGMainDisplayID()==id) break;
        [pulse setFrameOrigin:NSMakePoint(80+fmod(NSProcessInfo.processInfo.systemUptime*150,400),80)];
      }
      CFRunLoopRunInMode(kCFRunLoopDefaultMode, .08, false);
    }
    [testCard orderOut:nil];
    display = nil;
    CFRunLoopRunInMode(kCFRunLoopDefaultMode, .2, false);
  }
  return 0;
}
