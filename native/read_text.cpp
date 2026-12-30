#include <cstdio>
#include <string_view>
#ifdef _WIN32
#include <fcntl.h>
#include <io.h>
#endif

// Decode only complete, shortest-form UTF-8 sequences for Unicode scalar values.
static bool valid_text(std::string_view text) {
    bool nonblank = false;
    for (std::size_t i = 0; i < text.size();) {
        const unsigned char first = text[i++];
        if (first == 0) return false;
        if (first == ' ' || (first >= '\t' && first <= '\r')) continue;
        nonblank = true;
        if (first < 0x80) continue;
        if (first < 0xc2 || first > 0xf4) return false;
        const int extra = first < 0xe0 ? 1 : first < 0xf0 ? 2 : 3;
        char32_t value = first & (0x3f >> extra);
        for (int n = 0; n < extra; ++n) {
            if (i == text.size()) return false;
            const unsigned char next = text[i++];
            if ((next & 0xc0) != 0x80) return false;
            value = (value << 6) | (next & 0x3f);
        }
        if ((extra == 2 && value < 0x800) || (extra == 3 && value < 0x10000) ||
            (value >= 0xd800 && value <= 0xdfff) || value > 0x10ffff) return false;
    }
    return nonblank;
}

int main() {
#ifdef _WIN32
    if (_setmode(_fileno(stdin), _O_BINARY) == -1 ||
        _setmode(_fileno(stdout), _O_BINARY) == -1) return 1;
#endif
    static char input[2'000'003 + 1];
    const auto size = std::fread(input, 1, sizeof input, stdin);
    if (size == sizeof input || std::ferror(stdin)) return 1;
    std::string_view text(input, size);
    if (text.substr(0, 3) == "\xef\xbb\xbf") text.remove_prefix(3);
    if (!valid_text(text)) return 1;
    if (std::fwrite(text.data(), 1, text.size(), stdout) != text.size()) return 1;
    return std::fflush(stdout) == 0 ? 0 : 1;
}
