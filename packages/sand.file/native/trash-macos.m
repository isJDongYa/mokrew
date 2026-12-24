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

int main(int argc, const char *argv[]) {
    @autoreleasepool {
        if (argc != 2) return 2;
        NSString *path = [NSString stringWithUTF8String:argv[1]];
        if (!path || !path.isAbsolutePath) return 2;

        NSError *error = nil;
        NSURL *item = [NSURL fileURLWithPath:path];
        if (![[NSFileManager defaultManager] trashItemAtURL:item resultingItemURL:NULL error:&error]) {
            fprintf(stderr, "%s\n", error.localizedDescription.UTF8String ?: "Trash is unavailable");
            return 1;
        }
        return 0;
    }
}
