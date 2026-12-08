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
