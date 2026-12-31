#include <limits.h>
#include <stdint.h>
#include <stdio.h>
#include <string.h>
#include <unistd.h>
#include <mach-o/dyld.h>
int main(void) {
    char path[PATH_MAX];
    uint32_t size = sizeof(path);
    if (_NSGetExecutablePath(path, &size) != 0) return 1;
    /* path = .../Contents/MacOS/ProgressLedger -> script = .../Contents/Resources/launcher.sh */
    char *slash = strrchr(path, '/');
    if (!slash) return 1;
    *slash = '\0';                    /* .../Contents/MacOS */
    slash = strrchr(path, '/');
    if (!slash) return 1;
    *slash = '\0';                    /* .../Contents */
    char script[PATH_MAX];
    snprintf(script, sizeof(script), "%s/Resources/launcher.sh", path);
    execl("/bin/bash", "bash", script, (char *)NULL);
    return 1;
}
