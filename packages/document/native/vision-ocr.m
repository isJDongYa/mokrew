#import <Foundation/Foundation.h>
#import <Vision/Vision.h>

static void writeJson(id value) {
    NSData *json = [NSJSONSerialization dataWithJSONObject:value options:0 error:NULL];
    [[NSFileHandle fileHandleWithStandardOutput] writeData:json];
}

int main(int argc, const char *argv[]) {
    @autoreleasepool {
        if (argc < 2) return 2;
        VNRecognizeTextRequest *request = [VNRecognizeTextRequest new];
        request.recognitionLevel = VNRequestTextRecognitionLevelAccurate;
        NSError *error = nil;
        NSArray<NSString *> *available = [request supportedRecognitionLanguagesAndReturnError:&error];
        if (!available) {
            fprintf(stderr, "%s\n", error.localizedDescription.UTF8String);
            return 1;
        }
        if (strcmp(argv[1], "languages") == 0) {
            writeJson(available);
            return 0;
        }
        if (strcmp(argv[1], "recognize") != 0) return 2;
        NSMutableArray<NSString *> *languages = [NSMutableArray array];
        for (int index = 2; index < argc; index++) {
            NSString *language = [NSString stringWithUTF8String:argv[index]];
            if (!language || ![available containsObject:language]) {
                fprintf(stderr, "Unsupported recognition language\n");
                return 2;
            }
            [languages addObject:language];
        }
        if (languages.count) {
            request.recognitionLanguages = languages;
        } else if (@available(macOS 13.0, *)) {
            request.automaticallyDetectsLanguage = YES;
        }
        request.usesLanguageCorrection = YES;
        NSData *image = [[NSFileHandle fileHandleWithStandardInput] readDataToEndOfFile];
        if (!image.length) return 2;
        VNImageRequestHandler *handler = [[VNImageRequestHandler alloc] initWithData:image options:@{}];
        if (![handler performRequests:@[request] error:&error]) {
            fprintf(stderr, "%s\n", error.localizedDescription.UTF8String);
            return 1;
        }
        NSMutableArray *lines = [NSMutableArray array];
        for (VNRecognizedTextObservation *observation in request.results) {
            VNRecognizedText *candidate = [observation topCandidates:1].firstObject;
            if (!candidate.string.length) continue;
            CGRect box = observation.boundingBox;
            [lines addObject:@{ @"text": candidate.string, @"confidence": @(candidate.confidence),
                @"rect": @[@(CGRectGetMinX(box)), @(CGRectGetMinY(box)), @(CGRectGetMaxX(box)), @(CGRectGetMaxY(box))] }];
        }
        writeJson(lines);
        return 0;
    }
}
