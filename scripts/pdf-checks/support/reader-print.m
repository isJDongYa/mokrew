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
// Standalone macOS reader and print witness. Uses the system reader and a private pasteboard.
#import <AppKit/AppKit.h>
#import <PDFKit/PDFKit.h>

static void require(BOOL ok, NSString *step) {
    if (!ok) { fprintf(stderr,"FAILED %s\n",step.UTF8String); exit(1); }
}
static NSURL *at(NSURL *folder, NSString *file) {
    return [folder URLByAppendingPathComponent:file];
}
static PDFDocument *readPDF(NSURL *url, NSInteger pages) {
    PDFDocument *doc=[[PDFDocument alloc] initWithURL:url];
    require(doc && !doc.isLocked && doc.pageCount==pages,url.lastPathComponent);
    return doc;
}
static void raster(PDFPage *page, NSURL *url) {
    CGRect rect=[page boundsForBox:kPDFDisplayBoxCropBox];
    NSBitmapImageRep *bmp=[[NSBitmapImageRep alloc] initWithBitmapDataPlanes:NULL
        pixelsWide:ceil(rect.size.width*2) pixelsHigh:ceil(rect.size.height*2)
        bitsPerSample:8 samplesPerPixel:4 hasAlpha:YES isPlanar:NO colorSpaceName:NSDeviceRGBColorSpace
        bytesPerRow:0 bitsPerPixel:0];
    NSGraphicsContext *ctx=[NSGraphicsContext graphicsContextWithBitmapImageRep:bmp];
    [NSGraphicsContext saveGraphicsState];
    [NSGraphicsContext setCurrentContext:ctx];
    CGContextScaleCTM(ctx.CGContext,2,2);
    CGContextSetRGBFillColor(ctx.CGContext,1,1,1,1);
    CGContextFillRect(ctx.CGContext,rect);
    [page drawWithBox:kPDFDisplayBoxCropBox toContext:ctx.CGContext];
    [NSGraphicsContext restoreGraphicsState];
    require([[bmp representationUsingType:NSBitmapImageFileTypePNG properties:@{}] writeToURL:url atomically:YES],@"raster");
}
static void printPDF(PDFDocument *pdf, NSURL *dest) {
    require(pdf.allowsPrinting && ![dest checkResourceIsReachableAndReturnError:NULL],@"print destination");
    NSPrintInfo *info=[[NSPrintInfo alloc] initWithDictionary:@{NSPrintJobDisposition:NSPrintSaveJob,
        NSPrintJobSavingURL:dest,NSPrintAllPages:@YES}];
    info.paperSize=CGSizeMake(612,792);
    info.topMargin=info.leftMargin=info.bottomMargin=info.rightMargin=0;
    info.horizontallyCentered=info.verticallyCentered=YES;
    NSPrintOperation *op=[pdf printOperationForPrintInfo:info scalingMode:kPDFPrintPageScaleDownToFit autoRotate:NO];
    op.showsPrintPanel=NO;
    op.showsProgressPanel=NO;
    require([op.printInfo.jobDisposition isEqual:NSPrintSaveJob] &&
        [op.printInfo.dictionary[NSPrintJobSavingURL] isEqual:dest],@"file-only print operation");
    require([op runOperation],@"PDFKit print");
    readPDF(dest,pdf.pageCount);
}
static PDFAnnotation *field(PDFDocument *pdf, NSString *key) {
    for (PDFAnnotation *a in [pdf pageAtIndex:0].annotations) if ([a.fieldName isEqual:key]) return a;
    require(NO,key);
    return nil;
}
int main(int argc,const char **argv) {
    @autoreleasepool {
        require(argc==6,@"usage: pdfkit body.pdf form.pdf output original.pdf independent-checked.pdf");
        [NSApplication sharedApplication];
        [NSApp setActivationPolicy:NSApplicationActivationPolicyProhibited];
        NSArray *args=NSProcessInfo.processInfo.arguments;
        NSURL *out=[NSURL fileURLWithPath:args[3] isDirectory:YES];
        PDFView *view=[[PDFView alloc] initWithFrame:NSMakeRect(0,0,840,700)];
        puts("STAGE body"); fflush(stdout);
        PDFDocument *body=readPDF([NSURL fileURLWithPath:args[1]],3);
        view.document=body;
        require(body.allowsCopying,@"text permissions");
        PDFSelection *hit=[body findString:@"GREEN" withOptions:0].firstObject;
        require(hit && [body indexForPage:hit.pages.firstObject]==0,@"updated paragraph");
        [view goToSelection:hit];
        view.currentSelection=hit;
        NSPasteboard *board=[NSPasteboard pasteboardWithUniqueName];
        require([board writeObjects:@[view.currentSelection.attributedString]],@"selection copy");
        NSString *copied=[board stringForType:NSPasteboardTypeString];
        [board releaseGlobally];
        require([copied isEqual:@"GREEN"],@"private pasteboard round trip");
        raster([body pageAtIndex:0],at(out,@"body.png"));
        printPDF(body,at(out,@"body.print.pdf"));
        puts("STAGE form"); fflush(stdout);
        PDFDocument *form=readPDF([NSURL fileURLWithPath:args[2]],1);
        view.document=form;
        PDFPage *first=[form pageAtIndex:0];
        PDFAnnotation *dispatch=field(form,@"Dispatch");
        PDFAnnotation *count=field(form,@"Count");
        PDFAnnotation *button=field(form,@"Done");
        NSString *value=[dispatch.widgetStringValue stringByReplacingOccurrencesOfString:@"\r" withString:@"\n"];
        NSLog(@"values %@ %@ %ld",value,count.widgetStringValue,(long)button.buttonWidgetState);
        require([value isEqual:@"Route 7\nBay 2"] && [count.widgetStringValue isEqual:@"OK"] &&
            button.buttonWidgetState==1,@"widget values");
        require([first annotationAtPoint:NSMakePoint(NSMidX(count.bounds),NSMidY(count.bounds))]==count,@"field hit");
        raster(first,at(out,@"form.png"));
        printPDF(form,at(out,@"form.print.pdf"));
        puts("STAGE external-write-control"); fflush(stdout);
        PDFDocument *control=readPDF([NSURL fileURLWithPath:args[4]],1);
        PDFAnnotation *before=field(control,@"Done");
        require(before.buttonWidgetState==0,@"control source");
        before.buttonWidgetState=1;
        require(before.buttonWidgetState==1,@"original field toggled");
        NSURL *comparison=at(out,@"reader-control.pdf");
        require([control writeToURL:comparison],@"reader control write");
        NSInteger controlState=field(readPDF(comparison,1),@"Done").buttonWidgetState;
        NSLog(@"control toggled %ld",(long)controlState);
        PDFDocument *checked=readPDF([NSURL fileURLWithPath:args[5]],1);
        PDFAnnotation *standalone=field(checked,@"Done");
        require(standalone.buttonWidgetState==1,@"independently checked input");
        standalone.buttonWidgetState=0;
        require(standalone.buttonWidgetState==0,@"independent control toggled");
        NSURL *off=at(out,@"reader-control-off.pdf");
        require([checked writeToURL:off],@"control save off");
        NSInteger independentState=field(readPDF(off,1),@"Done").buttonWidgetState;
        NSLog(@"independent off %ld",(long)independentState);
        puts("STAGE external-write-native"); fflush(stdout);
        count.widgetStringValue=@"AB";
        button.buttonWidgetState=0;
        require(button.buttonWidgetState==0 && [count.widgetStringValue isEqual:@"AB"],@"updated controls");
        raster(first,at(out,@"toggled.png"));
        NSURL *revised=at(out,@"reader-revision.pdf");
        require([form writeToURL:revised],@"external update");
        PDFDocument *reopened=readPDF(revised,1);
        require([field(reopened,@"Count").widgetStringValue isEqual:@"AB"],@"reopen text field");
        NSInteger reopenedState=field(reopened,@"Done").buttonWidgetState;
        NSLog(@"reopened button %ld",(long)reopenedState);
        raster([reopened pageAtIndex:0],at(out,@"reader-revision.png"));
        NSDictionary *summary=@{@"reader":@"macOS PDFKit",@"framework":[[NSBundle bundleForClass:PDFView.class]
          objectForInfoDictionaryKey:@"CFBundleVersion"]?:@"unknown",@"system":NSProcessInfo.processInfo.operatingSystemVersionString,
          @"selected":copied,@"pasteboard":@"unique attributed selection",@"initial":@[value,@"OK",@"Yes"],
          @"readerButtonAfterToggle":@0,@"reopened":@[@"AB",@(reopenedState)],@"sourceButtonAfterReaderSave":@(controlState),@"independentAfterReaderSave":@(independentState),@"printedPages":@[@3,@1]};
        require([[NSJSONSerialization dataWithJSONObject:summary options:0 error:NULL]
            writeToURL:at(out,@"reader.json") atomically:YES],@"report");
        puts("Verified PDFKit selection, local pasteboard, widgets, write, reopen and file printing");
    }
    return 0;
}
