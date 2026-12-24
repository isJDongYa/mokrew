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

static NSArray *issuesForText(NSSpellChecker *checker, NSString *text, NSString *language) {
    NSMutableArray *issues = [NSMutableArray array];
    NSUInteger offset = 0;
    while (offset < text.length && issues.count < 32) {
        NSArray<NSDictionary *> *details = nil;
        NSRange sentence = [checker checkGrammarOfString:text startingAt:offset language:language wrap:NO
            inSpellDocumentWithTag:0 details:&details];
        if (sentence.location == NSNotFound || !sentence.length || NSMaxRange(sentence) <= offset) break;
        for (NSDictionary *detail in details) {
            NSValue *position = detail[NSGrammarRange];
            NSRange local = position ? position.rangeValue : NSMakeRange(0, sentence.length);
            if (!local.length || NSMaxRange(local) > sentence.length) continue;
            NSString *description = detail[NSGrammarUserDescription] ?: @"";
            NSArray *suggestions = detail[NSGrammarCorrections] ?: @[];
            [issues addObject:@{@"start": @(sentence.location + local.location), @"length": @(local.length),
                @"description": description, @"suggestions": suggestions}];
        }
        offset = NSMaxRange(sentence);
    }
    return issues;
}

int main(void) {
    @autoreleasepool {
        NSData *input = NSFileHandle.fileHandleWithStandardInput.readDataToEndOfFile;
        if (input.length > 512 * 1024) return 1;
        NSDictionary *request = [NSJSONSerialization JSONObjectWithData:input options:0 error:NULL];
        if (![request isKindOfClass:NSDictionary.class] || ![request[@"texts"] isKindOfClass:NSArray.class]) return 1;
        NSString *language = request[@"language"];
        NSSpellChecker *checker = NSSpellChecker.sharedSpellChecker;
        NSMutableArray *result = [NSMutableArray array];
        for (id text in request[@"texts"]) {
            if (![text isKindOfClass:NSString.class]) return 1;
            [result addObject:issuesForText(checker, text, language)];
        }
        NSData *output = [NSJSONSerialization dataWithJSONObject:result options:0 error:NULL];
        if (!output) return 1;
        [NSFileHandle.fileHandleWithStandardOutput writeData:output];
    }
    return 0;
}
