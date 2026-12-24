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
#import <Foundation/Foundation.h>
#import <Vision/Vision.h>

static void writeJson(id value) {
    NSData *json = [NSJSONSerialization dataWithJSONObject:value options:0 error:NULL];
    [[NSFileHandle fileHandleWithStandardOutput] writeData:json];
}

static NSArray<NSNumber *> *rectValues(CGRect box) {
    return @[@(CGRectGetMinX(box)), @(CGRectGetMinY(box)), @(CGRectGetMaxX(box)), @(CGRectGetMaxY(box))];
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
        BOOL wordGeometry = argc > 2 && strcmp(argv[2], "--word-geometry") == 0;
        NSMutableArray<NSString *> *languages = [NSMutableArray array];
        for (int index = wordGeometry ? 3 : 2; index < argc; index++) {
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
            NSArray<VNRecognizedText *> *ranked = [observation topCandidates:wordGeometry ? 3 : 1];
            VNRecognizedText *candidate = ranked.firstObject;
            if (!candidate.string.length) continue;
            NSMutableDictionary *line = [@{ @"text": candidate.string, @"confidence": @(candidate.confidence),
                @"rect": rectValues(observation.boundingBox) } mutableCopy];
            if (wordGeometry) {
                NSMutableArray *words = [NSMutableArray array];
                [candidate.string enumerateSubstringsInRange:NSMakeRange(0, candidate.string.length)
                    options:NSStringEnumerationByWords | NSStringEnumerationSubstringNotRequired
                    usingBlock:^(NSString *substring, NSRange range, NSRange enclosing, BOOL *stop) {
                    VNRectangleObservation *word = [candidate boundingBoxForRange:range error:NULL];
                    if (word) [words addObject:@{ @"start": @(range.location), @"end": @(NSMaxRange(range)),
                        @"rect": rectValues(word.boundingBox) }];
                }];
                line[@"words"] = words;
                NSMutableArray *alternatives = [NSMutableArray array];
                for (VNRecognizedText *other in ranked) {
                    if (other != candidate && other.string.length) {
                        [alternatives addObject:@{@"text":other.string,@"confidence":@(other.confidence)}];
                    }
                }
                line[@"alternatives"] = alternatives;
            }
            [lines addObject:line];
        }
        if (wordGeometry) {
            writeJson(@{@"lines":lines,@"revision":@(request.revision),
                        @"system":[NSProcessInfo processInfo].operatingSystemVersionString});
        } else {
            writeJson(lines);
        }
        return 0;
    }
}
