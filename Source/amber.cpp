// ============================================================================
//  Amber
//  A VBScript-compatible scripting language, in one C++17 file.
//
//  - Lexer, recursive-descent parser and tree-walking evaluator
//  - Variant-style values with VBScript's coercion rules, error numbers and
//    TypeName results
//  - The complete VBScript function library, classes, On Error / Err, ByRef and
//    ByVal, Select Case, With, Execute / Eval / GetRef, ...
//  - Native objects created with New: Dictionary, List, RegExp, FileSystem,
//    Shell, Sound, Console, and on Windows also Mouse, Screen, Keyboard,
//    Clipboard and TextWindow. No COM involved.
//  - CreateObject / GetObject make real ActiveX/COM calls on Windows, e.g.
//    CreateObject("Excel.Application").
//  - The host object is "Amber": Amber.Echo, Amber.StdOut.Write, Amber.Quit, ...
//
//  Build, console host:
//    Linux/macOS  : g++ -std=c++17 -O2 amber.cpp -o amber
//    Windows MinGW: g++ -std=c++17 -O2 -static amber.cpp -o amber.exe -Wl,--stack,16777216 -lole32 -loleaut32 -luuid -lwinmm -lgdi32 -luser32 -ladvapi32 -lshell32
//    Windows MSVC : cl /std:c++17 /EHsc /O2 /utf-8 amber.cpp /link /STACK:16777216
//  Build, windowed host (Echo becomes a dialog, no console window):
//    Windows MinGW: the same, plus -DAMBER_GUI -mwindows, output amberw.exe
//    Windows MSVC : cl /std:c++17 /EHsc /O2 /utf-8 /DAMBER_GUI amber.cpp /Fe:amberw.exe /link /STACK:16777216 /SUBSYSTEM:WINDOWS
//
//  Run:  amber script.abs      or:  amber -e "Amber.Echo 1+2"
//
//  License: MIT
// ============================================================================
#define AMBER_VERSION_MAJOR 1
#define AMBER_VERSION_MINOR 1
#define AMBER_VERSION_BUILD 0
#define AMBER_VERSION_TEXT  "1.1.0"

#include <string>
#include <vector>
#include <memory>
#include <unordered_map>
#include <unordered_set>
#include <map>
#include <chrono>
#include <iterator>
#include <functional>
#include <cstdint>
#include <cstring>
#include <cmath>
#include <cctype>
#include <climits>
#include <limits>
#include <sstream>
#include <iostream>
#include <fstream>
#include <algorithm>
#include <stdexcept>
#include <new>
#include <ctime>
#include <set>
#include <filesystem>
#include <cerrno>
#include <cstdio>
#include <cstdlib>
namespace fs = std::filesystem;
#ifndef _WIN32
  #include <sys/types.h>
  #include <sys/stat.h>
  #include <sys/time.h>
  #include <sys/wait.h>     // exit codes for Shell.Run / Exec
  #include <sys/ioctl.h>    // TIOCGWINSZ for Console.Width/Height
  #include <sys/resource.h> // getrlimit: how much stack we may use
  #include <unistd.h>
  #include <termios.h>      // raw-mode key input for Console.ReadKey/Pause
  #include <fcntl.h>
  #include <signal.h>
  #include <poll.h>
  extern char** environ;
#endif

// ------------------------------------------------------------- platform libs
#if defined(_WIN32) && defined(_MSC_VER)
  #pragma comment(lib, "ole32.lib")
  #pragma comment(lib, "oleaut32.lib")
  #pragma comment(lib, "uuid.lib")
  #pragma comment(lib, "user32.lib")
  #pragma comment(lib, "gdi32.lib")
  #pragma comment(lib, "winmm.lib")
  #pragma comment(lib, "advapi32.lib")   // registry (Shell.RegRead/RegWrite/RegDelete)
  #pragma comment(lib, "shell32.lib")    // special folders, ShellExecuteEx
#endif

// ------------------------------------------------------------------ ui layer
// Definitions live near the bottom of the file, next to the platform code.
namespace ui {
    void echo(const std::string& text);
    long msgBox(const std::string& prompt, long flags, const std::string& title, double timeoutSec);
    bool inputBox(const std::string& prompt, const std::string& title, const std::string& def,
                  std::string& out, bool hasPos, long xTwips, long yTwips);   // false: cancelled
    void error(const std::string& text);
}

// ------------------------------------------------------------------ utilities
static std::string toLower(const std::string& s) {
    std::string r = s;
    for (char& c : r) if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
    return r;
}
static bool isAlphaC(char c) { return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z'); }
static bool isDigitC(char c) { return c >= '0' && c <= '9'; }
static bool isIdentC(char c) { return isAlphaC(c) || isDigitC(c) || c == '_'; }

// ------------------------------------------------------------------ text
// Strings are held as UTF-8 and measured in UTF-16 code units, because that is
// what every VBScript position and length counts.
static size_t u8Step(unsigned char c) {
    if (c < 0x80) return 1;
    if (c >= 0xF0) return 4;
    if (c >= 0xE0) return 3;
    if (c >= 0xC0) return 2;
    return 1;                       // stray continuation byte
}
static void utf8Append(std::string& o, unsigned long cp) {
    if (cp < 0x80) o += (char)cp;
    else if (cp < 0x800) {
        o += (char)(0xC0 | (cp >> 6));
        o += (char)(0x80 | (cp & 0x3F));
    } else if (cp < 0x10000) {
        o += (char)(0xE0 | (cp >> 12));
        o += (char)(0x80 | ((cp >> 6) & 0x3F));
        o += (char)(0x80 | (cp & 0x3F));
    } else {
        o += (char)(0xF0 | ((cp >> 18) & 0x07));
        o += (char)(0x80 | ((cp >> 12) & 0x3F));
        o += (char)(0x80 | ((cp >> 6) & 0x3F));
        o += (char)(0x80 | (cp & 0x3F));
    }
}
static std::string utf8Encode(unsigned long cp) { std::string o; utf8Append(o, cp); return o; }
// Decode the character at s[i] and advance i past it. Bytes that are not valid
// UTF-8 come back as themselves, so nothing is silently lost.
static unsigned long utf8Next(const std::string& s, size_t& i) {
    unsigned char c = (unsigned char)s[i];
    size_t need = u8Step(c);
    if (need == 1 || i + need > s.size()) { ++i; return c; }
    unsigned long cp = (need == 2) ? (c & 0x1Fu) : (need == 3) ? (c & 0x0Fu) : (c & 0x07u);
    for (size_t k = 1; k < need; ++k) {
        unsigned char q = (unsigned char)s[i + k];
        if ((q & 0xC0) != 0x80) { ++i; return c; }
        cp = (cp << 6) | (unsigned long)(q & 0x3F);
    }
    i += need;
    return cp;
}
static bool isPlainAscii(const char* p, size_t n) {
    size_t i = 0;
    for (; i + 8 <= n; i += 8) {
        uint64_t w; std::memcpy(&w, p + i, 8);
        if (w & 0x8080808080808080ULL) return false;
    }
    for (; i < n; ++i) if ((unsigned char)p[i] & 0x80) return false;
    return true;
}
static bool isValidUtf8(const std::string& s) {
    for (size_t i = 0; i < s.size(); ) {
        unsigned char c = (unsigned char)s[i];
        if (c < 0x80) { ++i; continue; }
        size_t n = (c >= 0xF0 && c <= 0xF4) ? 4 : (c >= 0xE0 && c < 0xF0) ? 3 : (c >= 0xC2 && c < 0xE0) ? 2 : 0;
        if (!n || i + n > s.size()) return false;
        for (size_t k = 1; k < n; ++k) if (((unsigned char)s[i + k] & 0xC0) != 0x80) return false;
        i += n;
    }
    return true;
}
static std::u16string toUtf16(const std::string& s) {
    std::u16string o; o.reserve(s.size());
    for (size_t i = 0; i < s.size(); ) {
        unsigned long cp = utf8Next(s, i);
        if (cp >= 0x10000) {
            cp -= 0x10000;
            o += (char16_t)(0xD800 + (cp >> 10));
            o += (char16_t)(0xDC00 + (cp & 0x3FF));
        } else o += (char16_t)cp;
    }
    return o;
}
static std::string fromUtf16(const char16_t* p, size_t n) {
    std::string o; o.reserve(n);
    for (size_t i = 0; i < n; ++i) {
        unsigned long c = p[i];
        if (c >= 0xD800 && c <= 0xDBFF && i + 1 < n && p[i + 1] >= 0xDC00 && p[i + 1] <= 0xDFFF) {
            c = 0x10000 + ((c - 0xD800) << 10) + (p[i + 1] - 0xDC00u);
            ++i;
        }
        utf8Append(o, c);
    }
    return o;
}
static std::string fromUtf16(const std::u16string& s) { return fromUtf16(s.data(), s.size()); }
// Join two strings. Two halves of a surrogate pair, built one ChrW at a time,
// become one real character again.
static void appendText(std::string& a, const std::string& b) {
    if (b.size() >= 3 && (unsigned char)b[0] == 0xED && (unsigned char)b[1] >= 0xB0 && a.size() >= 3) {
        size_t n = a.size() - 3;
        if ((unsigned char)a[n] == 0xED && (unsigned char)a[n + 1] >= 0xA0 && (unsigned char)a[n + 1] < 0xB0) {
            size_t i = n, j = 0;
            unsigned long hi = utf8Next(a, i), lo = utf8Next(b, j);
            a.resize(n);
            utf8Append(a, 0x10000 + ((hi - 0xD800) << 10) + (lo - 0xDC00));
            a.append(b, j, std::string::npos);
            return;
        }
    }
    a += b;
}

// Windows-1252 mappings for bytes 0x80-0x9F, where it differs from Latin-1.
static const unsigned short kCp1252High[32] = {
    0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021,
    0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008D, 0x017D, 0x008F,
    0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014,
    0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x017E, 0x0178
};
static std::string cp1252ToUtf8(const std::string& s) {
    std::string o; o.reserve(s.size() + s.size() / 8);
    for (char ch : s) {
        unsigned char c = (unsigned char)ch;
        if (c < 0x80) o += ch;
        else utf8Append(o, (c <= 0x9F) ? kCp1252High[c - 0x80] : c);
    }
    return o;
}
static std::string utf8ToCp1252(const std::string& s) {
    std::string o; o.reserve(s.size());
    for (size_t i = 0; i < s.size(); ) {
        unsigned long cp = utf8Next(s, i);
        if (cp < 0x80 || (cp >= 0xA0 && cp <= 0xFF)) { o += (char)cp; continue; }
        char out = '?';
        for (int k = 0; k < 32; ++k) if (kCp1252High[k] == cp) { out = (char)(0x80 + k); break; }
        o += out;
    }
    return o;
}
// The machine's ANSI code page (Windows asks the OS; elsewhere Windows-1252).
static std::string ansiToUtf8(const std::string& s);
static std::string utf8ToAnsi(const std::string& s);

// Decode the bytes of a text file: a byte-order mark wins, then valid UTF-8,
// and anything else is taken for the machine's ANSI code page, which is what
// older .vbs and .txt files use.
enum class TextEnc { Utf8, Utf8Bom, Utf16LE, Utf16BE, Ansi };
static std::string decodeText(const std::string& raw, TextEnc* enc = nullptr, bool forceUtf16 = false) {
    auto U = [&](size_t i) { return (unsigned char)raw[i]; };
    TextEnc dummy; TextEnc& e = enc ? *enc : dummy;
    auto wide = [&](size_t from, bool be) {
        std::u16string w; w.reserve((raw.size() - from) / 2);
        for (size_t i = from; i + 1 < raw.size(); i += 2)
            w += be ? (char16_t)((U(i) << 8) | U(i + 1)) : (char16_t)(U(i) | (U(i + 1) << 8));
        return fromUtf16(w);
    };
    if (raw.size() >= 3 && U(0) == 0xEF && U(1) == 0xBB && U(2) == 0xBF) { e = TextEnc::Utf8Bom; return raw.substr(3); }
    if (raw.size() >= 2 && U(0) == 0xFF && U(1) == 0xFE) { e = TextEnc::Utf16LE; return wide(2, false); }
    if (raw.size() >= 2 && U(0) == 0xFE && U(1) == 0xFF) { e = TextEnc::Utf16BE; return wide(2, true); }
    if (forceUtf16) { e = TextEnc::Utf16LE; return wide(0, false); }
    if (isValidUtf8(raw)) { e = TextEnc::Utf8; return raw; }
    e = TextEnc::Ansi;
    return ansiToUtf8(raw);
}

// Paths: every std::string in this program is UTF-8, on every platform.
#ifdef _WIN32
static fs::path U8(const std::string& s) { const std::u16string w = toUtf16(s); return fs::path(std::wstring(w.begin(), w.end())); }
#else
static fs::path U8(const std::string& s) { return fs::path(s); }
#endif
static std::string P8(const fs::path& p) { const auto s = p.u8string(); return std::string(s.begin(), s.end()); }     // char8_t since C++20
// Scripts write "folder\file.txt"; let that work everywhere.
static std::string osPath(std::string p) {
#ifndef _WIN32
    std::replace(p.begin(), p.end(), '\\', '/');
#endif
    return p;
}
#ifdef _WIN32
static const char kSep = '\\';
#else
static const char kSep = '/';
#endif
static bool isSep(char c) { return c == '/' || (kSep == '\\' && c == '\\'); }
static std::string fullPathName(const std::string& p);              // platform layer: from the current folder, without . and ..

// Path arithmetic on text. std::filesystem is not used for this, because not
// every Windows version of it knows \\server\share.
namespace path {
    static std::string trimmed(const std::string& p) {               // without trailing separators, but C:\ stays
        size_t n = p.size();
        while (n > 1 && isSep(p[n - 1]) && !(kSep == '\\' && n == 3 && p[1] == ':')) --n;
        return p.substr(0, n);
    }
    static size_t rootLen(const std::string& p) {                    // C:\ , C: , \\server\share , /
        if (kSep == '\\') {
            if (p.size() >= 2 && p[1] == ':' && isAlphaC(p[0])) return p.size() > 2 && isSep(p[2]) ? 3 : 2;
            if (p.size() > 2 && isSep(p[0]) && isSep(p[1])) {
                size_t k = 2; int parts = 0;
                while (k < p.size()) { if (isSep(p[k]) && ++parts == 2) break; ++k; }
                return k;
            }
        }
        return !p.empty() && isSep(p[0]) ? 1 : 0;
    }
    static std::string fileName(const std::string& p0) {
        std::string p = trimmed(p0); size_t r = rootLen(p), k = p.size();
        while (k > r && !isSep(p[k - 1])) --k;
        return p.substr(k);
    }
    static std::string parent(const std::string& p0) {
        std::string p = trimmed(p0); size_t r = rootLen(p), k = p.size();
        if (k <= r) return std::string();
        while (k > r && !isSep(p[k - 1])) --k;
        while (k > r && isSep(p[k - 1])) --k;
        return p.substr(0, k);
    }
    static std::string extension(const std::string& p) { std::string f = fileName(p); size_t d = f.rfind('.'); return d == std::string::npos ? std::string() : f.substr(d + 1); }
    static std::string baseName(const std::string& p)  { std::string f = fileName(p); size_t d = f.rfind('.'); return d == std::string::npos ? f : f.substr(0, d); }
    static std::string drive(const std::string& p) {
        size_t r = rootLen(p);
        std::string d = p.substr(0, r);
        if (kSep == '\\' && d.size() == 3 && d[1] == ':') d.pop_back();
        if (kSep == '\\' && isSep(d[0]) && d.find_first_of("\\/", 2) == std::string::npos) return std::string();      // \\server alone
        return d;
    }
    static std::string join(const std::string& a, const std::string& b) {
        if (a.empty()) return b;
        if (kSep == '\\' && a.back() == ':') return a + b;
        if (isSep(a.back())) return a + (!b.empty() && isSep(b[0]) ? b.substr(1) : b);
        return !b.empty() && isSep(b[0]) ? a + b : a + kSep + b;
    }
    static std::string absolute(const std::string& p) {
        std::error_code ec;
        std::string r = p.empty() ? P8(fs::current_path(ec)) : fullPathName(p);
        return trimmed(r.empty() ? p : r);
    }
}
static bool readFileBytes(const std::string& path, std::string& out) {
    std::ifstream f(U8(path), std::ios::binary);
    if (!f) return false;
    std::ostringstream ss;
    if (f.peek() != std::ifstream::traits_type::eof()) ss << f.rdbuf();
    out = ss.str();
    return true;
}

// ------------------------------------------------------------------ forwards
class Interpreter;
struct IObject;
using ObjectPtr = std::shared_ptr<IObject>;
struct ArrayData;
using ArrayPtr = std::shared_ptr<ArrayData>;

// -------------------------------------------------------------- error / signal
// A runtime error. Number, description and source map onto the Err object.
struct AmberError {
    long number;
    std::string source;
    std::string description;
    long line = 0;             // where it happened (0 = not known yet)
    long col  = 0;
    int  file = 0;             // index into the interpreter's list of source files
    bool raised = false;       // by Err.Raise, which has filled in the Err object
    bool shown = false;        // the user has seen it
    AmberError(long n, std::string d, std::string src = "Amber runtime error")
        : number(n), source(std::move(src)), description(std::move(d)) {}
};
[[noreturn]] static void raiseErr(long n, const std::string& d) { throw AmberError(n, d); }
[[noreturn]] static void errBadCall()              { raiseErr(5, "Invalid procedure call or argument"); }
[[noreturn]] static void errOverflow()             { raiseErr(6, "Overflow"); }
[[noreturn]] static void errMismatch()             { raiseErr(13, "Type mismatch"); }
[[noreturn]] static void errNull()                 { raiseErr(94, "Invalid use of Null"); }
[[noreturn]] static void errMember(const std::string& n) {
    raiseErr(438, "Object doesn't support this property or method" + (n.empty() ? std::string() : ": '" + n + "'"));
}
[[noreturn]] static void errArgCount(const std::string& n) {
    raiseErr(450, "Wrong number of arguments or invalid property assignment" + (n.empty() ? std::string() : ": '" + n + "'"));
}

// The properties of the native objects that never take an argument.
static bool isPlainProperty(const std::string& lname) {
    static const std::unordered_set<std::string> all = {
        "atendofline", "atendofstream", "attributes", "availablespace", "buildversion", "column", "comparemode", "count", "currentdirectory",
        "datecreated", "datelastaccessed", "datelastmodified", "drive", "driveletter", "drivetype", "exitcode", "filesystem", "firstindex", "freespace",
        "fullname", "global", "ignorecase", "interactive", "isready", "isrootfolder", "length", "line", "multiline", "name", "parentfolder",
        "path", "pattern", "processid", "rootfolder", "scriptfullname", "scriptname", "scriptpath", "serialnumber", "sharename", "shortname",
        "shortpath", "size", "status", "timeout", "totalsize", "type", "value", "version", "volumename"};
    return all.count(lname) != 0;
}
// x.Size = 1 when there is a Size, but one that can only be read.
[[noreturn]] static void errReadOnly(const std::string& name) {
    const std::string n = toLower(name);
    if (n.empty() || isPlainProperty(n) || n == "drives" || n == "named" || n == "submatches") errArgCount(name);
    errMember(name);
}

struct QuitSignal { int code; };   // thrown by Amber.Quit

// Runaway recursion must end in a catchable error 28, never in a crash, so the
// evaluator and the parser compare the address of a local with these limits.
static const char* g_stackBase = nullptr;
static size_t      g_stackRoom = 6u * 1024u * 1024u;
static void stackCheck() {
    char here; const char* p = &here;
    size_t used = (p < g_stackBase) ? (size_t)(g_stackBase - p) : (size_t)(p - g_stackBase);
    if (g_stackBase && used > g_stackRoom) raiseErr(28, "Out of stack space");
}

// ---------------------------------------------------------------- Value type
// The text of a string value. Shared between copies of the value and never
// changed while shared. Positions are looked up through a small cache, so a
// loop over Mid(s, i, 1) stays linear even when s holds accented characters.
struct StrBox {
    std::string s;
    mutable signed char ascii = -1;             // 1 yes, 0 no, -1 not looked at yet
    mutable size_t units = (size_t)-1;          // length in UTF-16 units
    mutable size_t curU = 0, curB = 0;          // the last position looked up
    explicit StrBox(std::string x) : s(std::move(x)) {}

    bool isAscii() const {
        if (ascii < 0) ascii = isPlainAscii(s.data(), s.size()) ? 1 : 0;
        return ascii == 1;
    }
    size_t length() const {
        if (isAscii()) return s.size();
        if (units == (size_t)-1) {
            size_t n = 0;
            for (size_t i = 0; i < s.size(); ) { size_t st = step(i); n += (st == 4) ? 2 : 1; i += st; }
            units = n;
        }
        return units;
    }
    size_t step(size_t i) const {
        size_t st = u8Step((unsigned char)s[i]);
        return (i + st > s.size()) ? 1 : st;
    }
    // Byte offset of UTF-16 unit `u`; the end of the text when u is beyond it. In
    // the middle of a surrogate pair: the end of that character, or its start
    // with *inPair set when the caller asks.
    size_t byteOf(size_t u, bool* inPair = nullptr) const {
        if (isAscii()) return u < s.size() ? u : s.size();
        if (u < curU) {
            if (curU - u < u) {                              // nearer to the cached spot than to the start
                while (curB > 0 && curU > u) {
                    do { --curB; } while (curB > 0 && ((unsigned char)s[curB] & 0xC0) == 0x80);
                    curU -= (step(curB) == 4) ? 2 : 1;
                }
                if (curU == u) return curB;
            }
            curU = 0; curB = 0;
        }
        while (curB < s.size() && curU < u) {
            size_t st = step(curB);
            curU += (st == 4) ? 2 : 1;
            curB += st;
        }
        size_t r = curB;
        if (curU > u) {                                      // stopped inside a pair: do not cache
            curU = 0; curB = 0;
            if (inPair) { *inPair = true; return r - 4; }
        }
        return r;
    }
    size_t unitOf(size_t byte) const {                       // the reverse: byte offset -> unit index
        if (isAscii()) return byte;
        size_t i = 0, n = 0;
        if (byte >= curB) { i = curB; n = curU; }
        while (i < s.size() && i < byte) { size_t st = step(i); n += (st == 4) ? 2 : 1; i += st; }
        if (i == byte) { curU = n; curB = i; }
        return n;
    }
};

// The dynamic "Variant".
class Value {
public:
    enum class Type : unsigned char {
        Empty, Null, Bool, Int, Int64, Currency, Date, Double, String, Object, Array,
        Missing                       // an argument that was left out: F(1, , 3)
    };
    // VBScript distinguishes a 16-bit Integer from a 32-bit Long from a Byte. All
    // three live in Type::Int; this says which one. TypeName, VarType and Hex show it.
    enum class ISub : unsigned char { Long, Integer, Byte };

    Type type = Type::Empty;
    ISub isub = ISub::Long;
    bool single = false;              // a Type::Double holding a Single
    bool fixed = false;               // an array variable declared with a size: no ReDim
    union {
        bool      b;
        int32_t   i;
        long long i64;                // Int64; for Currency the amount times 10000
        double    d;                  // Double, and Date as an OLE serial
    };
    std::shared_ptr<void> ref;        // StrBox, IObject or ArrayData; null object = Nothing

    Value() : i64(0) {}

    static Value empty()            { return Value(); }
    static Value null()             { Value v; v.type = Type::Null; return v; }
    static Value missing()          { Value v; v.type = Type::Missing; return v; }
    static Value nothing()          { Value v; v.type = Type::Object; return v; }
    static Value boolean(bool x)    { Value v; v.type = Type::Bool; v.b = x; return v; }
    static Value integer(int32_t x) { Value v; v.type = Type::Int; v.i = x; return v; }                                  // Long
    static Value int16(int16_t x)   { Value v; v.type = Type::Int; v.i = x; v.isub = ISub::Integer; return v; }
    static Value byteVal(unsigned char x) { Value v; v.type = Type::Int; v.i = x; v.isub = ISub::Byte; return v; }
    static Value big(long long x)   { Value v; v.type = Type::Int64; v.i64 = x; return v; }
    static Value currency(long long scaled) { Value v; v.type = Type::Currency; v.i64 = scaled; return v; }
    static Value date(double x)     { Value v; v.type = Type::Date; v.d = x; return v; }
    static Value number(double x)   { Value v; v.type = Type::Double; v.d = x; return v; }
    static Value sng(double x)      { Value v; v.type = Type::Double; v.d = (double)(float)x; v.single = true; return v; }
    static Value str(std::string x) { Value v; v.type = Type::String; v.ref = std::make_shared<StrBox>(std::move(x)); return v; }
    static Value object(ObjectPtr o){ Value v; v.type = Type::Object; v.ref = std::move(o); return v; }
    static Value array(ArrayPtr a)  { Value v; v.type = Type::Array;  v.ref = std::move(a); return v; }
    static Value count(size_t n)    { return n <= (size_t)INT32_MAX ? integer((int32_t)n) : big((long long)n); }

    // ---- access to the shared part (only valid for the matching type) ----
    const std::string& s() const { return static_cast<StrBox*>(ref.get())->s; }
    StrBox*    box()    const { return static_cast<StrBox*>(ref.get()); }
    IObject*   obj()    const { return static_cast<IObject*>(ref.get()); }
    ObjectPtr  objPtr() const { return std::static_pointer_cast<IObject>(ref); }
    inline ArrayData* arr() const;    // the elements, unpacked if need be
    ArrayData* arrRaw() const { return static_cast<ArrayData*>(ref.get()); }
    ArrayPtr   arrPtr() const { arr(); return std::static_pointer_cast<ArrayData>(ref); }

    bool isEmpty()   const { return type == Type::Empty; }
    bool isNull()    const { return type == Type::Null; }
    bool isMissing() const { return type == Type::Missing; }
    bool isString()  const { return type == Type::String; }
    bool isDate()    const { return type == Type::Date; }
    bool isObject()  const { return type == Type::Object; }
    bool isArray()   const { return type == Type::Array; }
    bool isNothing() const { return type == Type::Object && !ref; }
    // The subtypes VBScript treats as 16-bit in arithmetic.
    bool isNarrowInt() const { return (type == Type::Int && isub != ISub::Long) || type == Type::Bool || type == Type::Empty; }
    bool isIntish()    const { return type == Type::Int || type == Type::Int64 || type == Type::Bool || type == Type::Empty; }

    // ---- coercions, with VBScript's rules and errors ----
    bool        toBool() const;
    double      toDouble() const;
    long long   toI64() const;        // rounds half to even; error 6 beyond 64 bits
    int32_t     toLong() const;       // as toI64, error 6 beyond a Long
    std::string toStr() const;        // CStr / display
    std::string typeNameStr() const;  // TypeName()
    int         varType() const;      // VarType()
    bool        looksNumeric() const; // IsNumeric()
};

// The arguments of a call. `refs[k]` points at the variable or array element
// behind argument k when it may be passed ByRef, and is null otherwise.
struct Args : std::vector<Value> {
    using std::vector<Value>::vector;
    std::vector<Value*> refs;                    // the variable behind an argument, if it is one
    std::vector<std::shared_ptr<void>> pins;     // keeps those targets alive during the call
    Value* refAt(size_t k) const { return k < refs.size() ? refs[k] : nullptr; }
    bool has(size_t k) const { return k < size() && !(*this)[k].isMissing(); }
    void reset() { clear(); refs.clear(); pins.clear(); }
};

// -------------------------------------------------------------- ArrayData
// N-dimensional array, lower bounds always 0. Copies of an array value share
// one ArrayData until somebody writes to it (see uniqueArray).
// Values can hold each other in a chain: a linked list of 100,000 objects, say.
// Letting go of the first must not recurse that deep, so beyond a certain depth
// the contents are set aside and destroyed after the stack has unwound.
static void disposeValues(std::vector<Value>& vals) {
    static int depth = 0;
    static std::vector<std::shared_ptr<void>> later;
    if (depth >= 100) {
        for (Value& v : vals) if (v.ref && !v.isString()) later.push_back(std::move(v.ref));
        vals.clear();
        return;
    }
    ++depth;
    vals.clear();
    if (--depth > 0) return;
    while (!later.empty()) {
        std::shared_ptr<void> r = std::move(later.back());
        later.pop_back();
        ++depth; r.reset(); --depth;
    }
}

struct ArrayData {
    ~ArrayData() { disposeValues(data); }
    std::vector<int> uppers;          // the last index per dimension; none = Dim a()
    std::vector<int> lowers;          // the first one, when not every dimension starts at 0: only arrays from COM (Excel's Range.Value starts at 1)
    std::vector<Value> data;
    int  elem = 12;                   // what a COM array was declared to hold, as VarType counts; 12: anything
    int  pins = 0;                    // in use by For Each or as a ByRef element
    // Binary data from COM (a download, a file read by ADODB.Stream) stays one
    // block of bytes until a script looks at single elements.
    bool bytes = false, packed = false;
    std::string raw;
    void unpack() {
        if (!packed) return;
        data.clear(); data.reserve(raw.size());
        for (char c : raw) data.push_back(Value::byteVal((unsigned char)c));
        packed = false; std::string().swap(raw);
    }
    std::string byteString() const {
        if (packed) return raw;
        std::string s; s.reserve(data.size());
        for (const Value& v : data) s += (char)v.toI64();
        return s;
    }

    int lower(size_t k) const { return lowers.empty() ? 0 : lowers[k]; }
    size_t size(size_t k) const { return (size_t)((long long)uppers[k] - lower(k) + 1); }
    size_t total() const {
        if (uppers.empty()) return 0;
        size_t n = 1;
        for (size_t d = 0; d < uppers.size(); ++d) {
            const size_t k = size(d);
            if (k && n > ((size_t)-1) / 64 / k) raiseErr(7, "Out of memory");
            n *= k;
        }
        return n;
    }
    size_t flatIndex(const int* idx, size_t n) const {
        if (n != uppers.size()) raiseErr(9, "Subscript out of range");
        size_t flat = 0;
        for (size_t k = 0; k < n; ++k) {
            if (idx[k] < lower(k) || idx[k] > uppers[k]) raiseErr(9, "Subscript out of range");
            flat = flat * size(k) + (size_t)((long long)idx[k] - lower(k));
        }
        return flat;
    }
    void allocate(const std::vector<int>& newUppers) {
        for (int u : newUppers) if (u < -1) raiseErr(9, "Subscript out of range");
        ArrayData probe; probe.uppers = newUppers;
        std::vector<Value> nd(probe.total());
        uppers = newUppers; lowers.clear(); elem = 12; bytes = false;
        data.swap(nd);
    }
    // ReDim Preserve: only the last dimension may change.
    void resizeKeeping(const std::vector<int>& newUppers) {
        if (uppers.empty()) { allocate(newUppers); return; }
        if (newUppers.size() != uppers.size() || newUppers.back() < lower(uppers.size() - 1) - 1) raiseErr(9, "Subscript out of range");
        for (size_t k = 0; k + 1 < uppers.size(); ++k)
            if (newUppers[k] != uppers[k]) raiseErr(9, "Subscript out of range");
        ArrayData probe; probe.uppers = newUppers; probe.lowers = lowers;
        size_t want = probe.total();
        if (uppers.size() == 1) { data.resize(want); uppers = newUppers; return; }
        size_t oldRow = size(uppers.size() - 1), newRow = probe.size(uppers.size() - 1);
        size_t rows = oldRow ? data.size() / oldRow : 0, keep = std::min(oldRow, newRow);
        std::vector<Value> nd(want);
        for (size_t r = 0; r < rows; ++r)
            for (size_t c = 0; c < keep; ++c) nd[r * newRow + c] = std::move(data[r * oldRow + c]);
        uppers = newUppers;
        data.swap(nd);
    }
};
inline ArrayData* Value::arr() const { ArrayData* a = arrRaw(); if (a->packed) a->unpack(); return a; }
// Before writing into an array: give this variable its own copy if the data is
// still shared with another value.
static ArrayData* uniqueArray(Value& v) {
    ArrayData* a = v.arr();
    if (v.ref.use_count() > 1 + (long)a->pins) {
        auto c = std::make_shared<ArrayData>();
        c->uppers = a->uppers; c->lowers = a->lowers; c->elem = a->elem; c->data = a->data; c->bytes = a->bytes;
        v.ref = c;
        return c.get();
    }
    return a;
}
struct ArrayPin {
    ArrayPtr p;
    explicit ArrayPin(ArrayPtr x) : p(std::move(x)) { ++p->pins; }
    ~ArrayPin() { --p->pins; }
    ArrayPin(const ArrayPin&) = delete;
    ArrayPin& operator=(const ArrayPin&) = delete;
};
static Value makeArray(std::vector<Value> items) {
    auto ad = std::make_shared<ArrayData>();
    ad->uppers = { (int)items.size() - 1 };
    ad->data = std::move(items);
    return Value::array(ad);
}

// -------------------------------------------------------------- IObject
// Everything you can put a "." after: script classes, native and COM objects.
struct IObject : std::enable_shared_from_this<IObject> {
    IObject() = default;
    IObject(const IObject&) = delete;
    IObject& operator=(const IObject&) = delete;
    virtual ~IObject() = default;
    virtual std::string typeName() const { return "Object"; }

    // Property-get or method call (COM merges these; so do we). An empty name
    // means the default member, as in d("key").
    virtual Value get(Interpreter& in, const std::string& name, Args& args) = 0;

    // obj.Name = v (isSet false) or Set obj.Name = v (isSet true).
    virtual void set(Interpreter& in, const std::string& name, Args& args, const Value& val, bool isSet) {
        (void)in; (void)args; (void)val; (void)isSet;
        errReadOnly(name);
    }
    // Where x.name(args) is kept, for x.name(args)(i) = v. Null when it is not kept but made.
    virtual Value* slot(Interpreter& in, const std::string& lname, Args& args) { (void)in; (void)lname; (void)args; return nullptr; }
    // What x.y = obj, without Set, hands over: the object itself or its default value.
    virtual bool takesObjects() const { return false; }
    virtual bool saysGoodbye() const { return false; }               // it has a Class_Terminate to run
    // The default value, for `x = obj` and coercions. False: it has none.
    virtual bool tryDefault(Interpreter& in, Value& out) { (void)in; (void)out; return false; }
    // For Each. Calls `each` per element until it returns false. Returns false
    // when the object cannot be enumerated.
    virtual bool enumerate(Interpreter& in, const std::function<bool(const Value&)>& each) {
        (void)in; (void)each; return false;
    }
    // COM wrappers: a child object can depend on the object it came from, so the
    // evaluator keeps such intermediates alive until the statement ends.
    virtual bool isComRef() const { return false; }
    // Can its methods change their arguments? True for script classes and COM.
    virtual bool byRefArgs() const { return false; }
};

// ------------------------------------------------------------------- LOCALE
// VBScript formats and parses numbers and dates through the Windows locale, so
// on a Belgian machine CStr(2.5) is "2,5" and CDbl("1.5") is 15 (the dot being a
// thousands separator). Amber mirrors that: on Windows the OS is asked, on
// POSIX a small table is used so behaviour stays deterministic and testable.
struct LocaleInfo {
    int         lcid          = 1033;
    std::string decimalSep    = ".";
    std::string thousandsSep  = ",";
    std::string currencySym   = "$";
    int         currencyPos   = 0;   // LOCALE_ICURRENCY: 0 $1, 1 1$, 2 $ 1, 3 1 $
    int         currencyNeg   = 0;   // LOCALE_INEGCURR
    int         digits        = 2;   // decimals of FormatNumber when none are given
    std::string currencyDecimal = ".", currencyThousands = ",";
    int         currencyDigits = 2;
    bool        negParens     = false;    // -1 is written (1)
    bool        leadingZero   = true;
    bool        fromOS        = true;     // adopted from the machine rather than SetLocale
    bool        dayFirst      = false;    // d/m/y rather than m/d/y
    int         firstDay      = 1;        // 1 = Sunday .. 7 = Saturday
    int         firstWeek     = 1;        // vbFirstJan1 / vbFirstFourDays / vbFirstFullWeek
    unsigned    codePage      = 1252;     // what Chr and Asc count in
};
static LocaleInfo g_loc;
static void localeApply(int lcid);                                  // 0 = the OS user default
static bool localeByName(const std::string& name, int& lcid);       // "nl-be" -> 2067
// The platform layer. Windows hands these to the very functions VBScript uses
// (oleaut32), so results agree with it by construction.
static int  osParseNumber(const std::string& s, double& out);       // 0 ok, else an error number
static int  osParseDate(const std::string& s, bool us, double& out);// 0 ok, else an error number
static std::string osDateToStr(double serial);                      // CStr(date)
static std::string osFormatDateTime(double serial, int fmt);        // FormatDateTime, fmt 0-4
static std::string osMonthName(int mo, bool abbrev);                // mo 1-12
static std::string osDayName(int idx, bool abbrev);                 // idx 0 = Sunday
static std::string osChr(long long n);                              // Chr, in the code page of the locale; error 5 when out of range
static int  osAsc(unsigned long c);                                 // Asc
static int  osTwoDigitYearMax();                                    // 2049: "49" is 2049, "50" is 1950
static bool osParseCurrency(const std::string& s, long long& out);  // the amount times 10000; false: not in this shape
enum class MathFn { Sin, Cos, Atn, Exp, Log, Pow };
static double osMath(MathFn f, double x, double y = 0);             // Windows: by the library VBScript uses, to the last bit

// ------------------------------------------------------------------ numbers
static double roundHalfEven(double v) {
    double fl = std::floor(v), diff = v - fl;
    if (diff < 0.5) return fl;
    if (diff > 0.5) return fl + 1.0;
    return std::fmod(fl, 2.0) == 0.0 ? fl : fl + 1.0;     // .5 -> nearest even
}
// The first `prec` significant digits of v, which is not negative, and the power of
// ten the first of them stands for. A number exactly halfway goes up, as Windows
// does it; printf would go to the even digit.
static std::string digitsOf(double v, int prec, int& ex) {
    char b[48];
    auto print = [&](int n) {
        std::snprintf(b, sizeof b, "%.*E", n - 1, v);
        ex = std::atoi(std::strchr(b, 'E') + 1);
        return std::string(1, b[0]) + std::string(b + 2, (size_t)n - 1);
    };
    std::string d = print(prec);
    const int first = ex, next = ex - prec;               // `next`: the power of ten of the digit after the last
    bool ends;                                            // does v end at that digit?
    if (next < 0) { double t = std::ldexp(v, -next); ends = t == std::floor(t); }
    else { double p = 1; for (int k = 0; k < next && k < 23; ++k) p *= 10; ends = next < 23 && std::fmod(v, p) == 0; }
    if (!ends) return d;
    std::string all = print(prec + 1);                    // exact, then
    if (all.back() != '5') { ex = first; return d; }
    all.pop_back();
    size_t k = all.size();
    while (k > 0 && all[k - 1] == '9') all[--k] = '0';
    if (k > 0) ++all[k - 1]; else { all.insert(0, 1, '1'); all.pop_back(); ++ex; }
    return all;
}
// CStr of a Double (15 digits) or a Single (7).
static std::string numToStrPrec(double v, int prec) {
    if (std::isnan(v)) return "-1.#IND";
    if (std::isinf(v)) return v < 0 ? "-1.#INF" : "1.#INF";
    const std::string sign = v < 0 ? "-" : "";            // zero has none; in VBScript Fix(-0.3) prints as -0
    v = std::fabs(v);
    if (v < (prec >= 15 ? 1e15 : 1e7) && std::floor(v) == v) return sign + std::to_string((long long)v);
    int ex; std::string d = digitsOf(v, prec, ex);
    d.resize(d.find_last_not_of('0') + 1);
    const int n = (int)d.size(), decimals = n - ex - 1;
    // Written out while that takes no more decimals than there are significant
    // digits: 0.00001, but 3.33333333333333E-02 for 1/30 and 1E+18.
    if (ex >= prec || decimals > prec) {
        char e[8]; std::snprintf(e, sizeof e, "E%+03d", ex);
        return sign + d.substr(0, 1) + (n > 1 ? g_loc.decimalSep + d.substr(1) : std::string()) + e;
    }
    if (ex < 0) return sign + "0" + g_loc.decimalSep + std::string((size_t)(-ex - 1), '0') + d;
    if (decimals <= 0) return sign + d + std::string((size_t)-decimals, '0');
    return sign + d.substr(0, (size_t)ex + 1) + g_loc.decimalSep + d.substr((size_t)ex + 1);
}
static std::string numToStr(double v) { return numToStrPrec(v, 15); }
// A number as a Currency amount: times 10000, half to even, without the rounding
// error the multiplication itself would add. False when it does not fit.
static bool toAmount(double v, long long& out) {
    const double whole = std::trunc(v), p = (v - whole) * 10000.0;
    if (!(std::fabs(whole) <= 922337203685477.0)) return false;
    double r = roundHalfEven(p);
    if (std::fabs(p - std::trunc(p)) == 0.5) {             // a tie, unless the product was rounded to one
        const double lost = std::fma(v - whole, 10000.0, -p);
        if (lost != 0) r = lost > 0 ? std::floor(p) + 1 : std::floor(p);
    }
    const long long a = (long long)whole * 10000, b = (long long)r;
    if (b > 0 ? a > LLONG_MAX - b : a < LLONG_MIN - b) return false;
    out = a + b;
    return true;
}
// a * b for two amounts: exact, then rounded half to even. False when it does not fit.
static bool mulAmount(long long a, long long b, long long& out) {
    const bool neg = (a < 0) != (b < 0);
    const unsigned long long x = a < 0 ? 0ULL - (unsigned long long)a : (unsigned long long)a, y = b < 0 ? 0ULL - (unsigned long long)b : (unsigned long long)b;
    const unsigned long long low = 0xFFFFFFFFULL, ll = (x & low) * (y & low), lh = (x & low) * (y >> 32), hl = (x >> 32) * (y & low), hh = (x >> 32) * (y >> 32);
    const unsigned long long mid = (ll >> 32) + (lh & low) + (hl & low), top = hh + (lh >> 32) + (hl >> 32) + (mid >> 32);
    const unsigned long long part[4] = {top >> 32, top & low, mid & low, ll & low};
    unsigned long long q = 0, rest = 0;
    for (unsigned long long p : part) {                    // the 128 bits divided by 10000, 32 at a time
        const unsigned long long n = rest << 32 | p;
        if (q >> 32) return false;
        q = q << 32 | n / 10000; rest = n % 10000;
    }
    if (rest > 5000 || (rest == 5000 && (q & 1))) ++q;
    if (q > (unsigned long long)LLONG_MAX + (neg ? 1 : 0)) return false;
    out = neg ? (long long)(0ULL - q) : (long long)q;
    return true;
}
// The same for text: digits with at most four decimals, more than a Double can hold.
static bool digitsToAmount(const std::string& s, long long& out) {
    const bool neg = !s.empty() && s[0] == '-';
    const size_t first = neg ? 1 : 0, dot = s.find(g_loc.decimalSep);
    const unsigned long long room = ULLONG_MAX / 10 - 1;
    unsigned long long n = 0; int decimals = 0; size_t i = first;
    for (; i < s.size(); ++i) {
        if (i == dot && i > first) { i += g_loc.decimalSep.size() - 1; continue; }
        if (!isDigitC(s[i]) || n > room || (dot < i && ++decimals > 4)) return false;
        n = n * 10 + (unsigned)(s[i] - '0');
    }
    if (i == first) return false;
    for (; decimals < 4; ++decimals) { if (n > room) return false; n *= 10; }
    if (n > (unsigned long long)LLONG_MAX + (neg ? 1 : 0)) return false;
    out = neg ? (long long)(0ULL - n) : (long long)n;
    return true;
}
static std::string currencyToStr(long long c) {              // c is the amount times 10000
    unsigned long long u = c < 0 ? 0ULL - (unsigned long long)c : (unsigned long long)c;
    std::string out = (c < 0 ? "-" : "") + std::to_string(u / 10000);
    unsigned f = (unsigned)(u % 10000);
    if (f) {
        char b[8]; std::snprintf(b, sizeof b, "%04u", f);
        std::string d = b; while (d.back() == '0') d.pop_back();
        out += g_loc.decimalSep + d;
    }
    return out;
}
static bool isSpaceC(char c) { return c == ' ' || (c >= '\t' && c <= '\r'); }

// "&HFF" / "&O17" inside a string. Returns false when s is not of that form.
static bool parseRadix(const std::string& s, unsigned long long& out, bool& tooBig) {
    size_t a = 0, z = s.size();
    while (a < z && isSpaceC(s[a])) ++a;
    while (z > a && isSpaceC(s[z - 1])) --z;
    if (z - a < 3 || s[a] != '&') return false;
    char t = (char)std::tolower((unsigned char)s[a + 1]);
    int bits = (t == 'h') ? 4 : (t == 'o') ? 3 : 0;
    if (!bits) return false;
    unsigned long long v = 0; tooBig = false;
    for (size_t i = a + 2; i < z; ++i) {
        char c = (char)std::tolower((unsigned char)s[i]);
        int dg = isDigitC(c) ? c - '0' : (c >= 'a' && c <= 'f') ? c - 'a' + 10 : 99;
        if (dg >= (1 << bits)) {
            if (c == '&' && i + 1 == z && i > a + 2) break;      // &HFF& : the Long suffix
            return false;
        }
        if (v >> (64 - bits)) tooBig = true;
        v = (v << bits) | (unsigned)dg;
    }
    out = v;
    return true;
}
// Parse a whole string as a number: 0 = fine, 13 = not a number, 6 = too large.
static int parseNumber(const std::string& s, double& out) {
    size_t a = 0, z = s.size();
    while (a < z && isSpaceC(s[a])) ++a;
    while (z > a && isSpaceC(s[z - 1])) --z;
    if (a == z) return 13;
    // The everyday shape, [-]digits[.digits], needs neither locale tables nor the OS.
    size_t i = a; bool neg = false;
    if (s[i] == '-' || s[i] == '+') { neg = s[i] == '-'; ++i; }
    size_t d0 = i;
    while (i < z && isDigitC(s[i])) ++i;
    size_t nd = i - d0;
    if (nd && i == z && nd <= 15) {
        long long v = 0; for (size_t k = d0; k < i; ++k) v = v * 10 + (s[k] - '0');
        out = neg ? -(double)v : (double)v;
        return 0;
    }
    if (nd && i < z && g_loc.decimalSep.size() == 1 && s[i] == g_loc.decimalSep[0]) {
        size_t k = i + 1; while (k < z && isDigitC(s[k])) ++k;
        if (k == z && k > i + 1) {
            std::string t = s.substr(a, z - a);
            t[i - a] = '.';
            out = std::strtod(t.c_str(), nullptr);
            return std::isfinite(out) ? 0 : 6;
        }
    }
    unsigned long long hx; bool big;
    if (parseRadix(s, hx, big)) {
        if (big) return 6;
        // Eight hex digits are a Long, so &HFFFFFFFF is -1, as in source code.
        out = (hx > 0x7FFFFFFFULL && hx <= 0xFFFFFFFFULL) ? (double)(int32_t)(uint32_t)hx : (double)hx;
        return 0;
    }
    return osParseNumber(s.substr(a, z - a), out);
}

// FormatNumber (what 0), FormatCurrency (1) and FormatPercent (2) of a number, or of
// an amount times 10000. The three settings are -1 yes, 0 no, -2 whatever the locale says.
static std::string formatNumber(double v, const long long* amount, int digits, int lead, int paren, int group, int what) {
    if (digits < 0) digits = what == 1 ? g_loc.currencyDigits : g_loc.digits;
    const std::string& decSep = what == 1 ? g_loc.currencyDecimal : g_loc.decimalSep;
    const std::string& thouSep = what == 1 ? g_loc.currencyThousands : g_loc.thousandsSep;
    const bool neg = amount ? *amount < 0 : v < 0;                   // even if nothing but zeros is left: -0.004 is "-0.00"
    v = std::fabs(v);
    // Fifteen significant decimal digits, then round those half up, as Windows does.
    std::string ip, fp;
    if (amount) {
        ip = std::to_string(neg ? 0ULL - (unsigned long long)*amount : (unsigned long long)*amount);
        if (ip.size() < 5) ip.insert(0, 5 - ip.size(), '0');
        fp = ip.substr(ip.size() - 4); ip.resize(ip.size() - 4);
        if (what == 2) { fp = ip + fp; ip = fp.substr(0, fp.size() - 2); fp = fp.substr(fp.size() - 2); }
    } else {
        if (what == 2) v *= 100.0;
        if (!std::isfinite(v)) errOverflow();
        int ex; std::string m = digitsOf(v, 15, ex);
        if (ex >= 14) ip = m + std::string((size_t)(ex - 14), '0');
        else if (ex >= 0) { ip = m.substr(0, (size_t)ex + 1); fp = m.substr((size_t)ex + 1); }
        else { ip = "0"; fp = std::string((size_t)(-ex - 1), '0') + m; }
    }
    fp.resize(std::max(fp.size(), (size_t)digits + 1), '0');
    bool up = fp[(size_t)digits] >= '5';
    std::string all = ip + fp.substr(0, (size_t)digits);
    for (size_t k = all.size(); up && k-- > 0; ) { if (all[k] == '9') all[k] = '0'; else { ++all[k]; up = false; } }
    if (up) all = "1" + all;
    ip = all.substr(0, all.size() - (size_t)digits); fp = all.substr(all.size() - (size_t)digits);
    while (ip.size() > 1 && ip[0] == '0') ip.erase(0, 1);
    if (ip == "0" && digits > 0 && (lead == 0 || (lead == -2 && !g_loc.leadingZero))) ip.clear();
    if (group != 0) for (size_t k = ip.size(); k > 3; ) { k -= 3; ip.insert(k, thouSep); }
    std::string n = ip + (digits > 0 ? decSep + fp : std::string());
    if (what == 2) n += "%";
    if (what != 1) return !neg ? n : paren == -1 || (paren == -2 && g_loc.negParens) ? "(" + n + ")" : "-" + n;
    static const char* pos[4] = {"$1", "1$", "$ 1", "1 $"};
    static const char* negs[16] = {"($1)","-$1","$-1","$1-","(1$)","-1$","1-$","1$-","-1 $","-$ 1","1 $-","$ 1-","$ -1","1- $","($ 1)","(1 $)"};
    std::string f = !neg ? pos[g_loc.currencyPos & 3] : negs[g_loc.currencyNeg & 15];
    if (neg && paren == -1) f = std::string("(") + pos[g_loc.currencyPos & 3] + ")";
    if (neg && paren == 0 && f[0] == '(') f = std::string("-") + pos[g_loc.currencyPos & 3];
    std::string out;
    for (char c : f) { if (c == '$') out += g_loc.currencySym; else if (c == '1') out += n; else out += c; }
    return out;
}

// -------------------------------------------------------------------- dates
// OLE serial dates: whole days since 30 December 1899 plus the time of day as a
// fraction. Before that day the integer part is negative and the fraction still
// counts forward, so -1.5 is 29 December 1899 at noon.
static const double kMinDate = -657434.0;        // 1 January 100
static const double kMaxDate = 2958466.0;        // 1 January 10000, exclusive
static long daysFromCivil(long y, unsigned m, unsigned d) {      // days since 1970-01-01
    y -= m <= 2;
    const long era = (y >= 0 ? y : y - 399) / 400;
    const unsigned yoe = (unsigned)(y - era * 400);
    const unsigned doy = (153 * (m + (m > 2 ? (unsigned)-3 : 9u)) + 2) / 5 + d - 1;
    const unsigned doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    return era * 146097L + (long)doe - 719468L;
}
static const long kEpochShift = 25569;           // 1970-01-01 as an OLE serial
static bool isLeap(int y) { return (y % 4 == 0 && y % 100 != 0) || y % 400 == 0; }
static int daysInMonth(int y, int m) {
    static const int n[12] = {31,28,31,30,31,30,31,31,30,31,30,31};
    return (m == 2 && isLeap(y)) ? 29 : n[m - 1];
}
struct DateParts { int y, mo, d, h, mi, se; };
static double joinDate(long day, double frac) {  // day number + time of day -> serial
    return day >= 0 ? (double)day + frac : (double)day - frac;
}
static void splitSerial(double serial, long& day, long& secs) {
    double whole = std::trunc(serial);
    day = (long)whole;
    secs = (long)std::floor(std::fabs(serial - whole) * 86400.0 + 0.5);
    if (secs >= 86400) { secs -= 86400; ++day; }
}
static DateParts dateParts(double serial) {
    if (!(serial >= kMinDate && serial < kMaxDate)) errBadCall();
    long day, secs; splitSerial(serial, day, secs);
    long z = day - kEpochShift + 719468;
    const long era = (z >= 0 ? z : z - 146096) / 146097;
    const unsigned doe = (unsigned)(z - era * 146097);
    const unsigned yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    const unsigned doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    const unsigned mp = (5 * doy + 2) / 153;
    DateParts p;
    p.d = (int)(doy - (153 * mp + 2) / 5 + 1);
    p.mo = (int)(mp < 10 ? mp + 3 : mp - 9);
    p.y = (int)((long)yoe + era * 400 + (p.mo <= 2 ? 1 : 0));
    p.h = (int)(secs / 3600); p.mi = (int)(secs / 60 % 60); p.se = (int)(secs % 60);
    return p;
}
static long dayNumber(int y, int m, int d) { return daysFromCivil(y, (unsigned)m, (unsigned)d) + kEpochShift; }
// Whole seconds as a fraction of a day, computed so that equal times compare equal.
static double timeFrac(long secs) { return (double)secs / 86400.0; }
static double makeSerial(int y, int mo, int d, long secs) { return joinDate(dayNumber(y, mo, d), timeFrac(secs)); }
static int expandYear(int y) {                    // two-digit years: 0-49 -> 2000s, 50-99 -> 1900s
    if (y < 0 || y > 99) return y;
    int mx = osTwoDigitYearMax();
    int c = mx / 100 * 100 + y;
    return c > mx ? c - 100 : c;
}
// DateSerial: months and days outside their range roll over into the next unit.
// VBScript stops at 32767, for the seconds of TimeSerial too.
static void serialPart(long long n) { if (n < -1000000000 || n > 1000000000) errOverflow(); }
static double dateSerial(long long y, long long m, long long d) {
    serialPart(y); serialPart(m); serialPart(d);
    long long yy = y < 0 ? osTwoDigitYearMax() / 100 * 100 + y : expandYear((int)y);      // -1 is the year before 0, which is 2000
    long long mm = m - 1;
    yy += mm / 12; mm %= 12;
    if (mm < 0) { mm += 12; --yy; }
    if (yy < 100 && yy >= 0 && y >= 100) errBadCall();
    if (yy < 0 || yy > 9999) errBadCall();
    const double r = (double)(dayNumber((int)yy, (int)mm + 1, 1) + (d - 1));
    if (!(r >= kMinDate && r < kMaxDate)) errBadCall();
    return r;
}
static double timeSerial(long long h, long long m, long long s) {
    serialPart(h); serialPart(m); serialPart(s);
    const double r = (double)(h * 3600 + m * 60 + s) / 86400.0;      // a plain number: -1 second shows as 0:00:01
    if (!(r >= kMinDate && r < kMaxDate)) errOverflow();
    return r;
}
static std::string dateToDisplayString(double serial) { return osDateToStr(serial); }

// Local time with sub-second precision: seconds since midnight and the date.
struct LocalNow { int y, mo, d, h, mi, se; double frac; };
static LocalNow localNow();                       // platform layer
static double nowSerial() { LocalNow n = localNow(); return makeSerial(n.y, n.mo, n.d, n.h * 3600L + n.mi * 60L + n.se); }

// Day of the week, 1 = Sunday .. 7 = Saturday, of a day number.
static int weekdayOf(long day) { long w = (day - 1) % 7; if (w < 0) w += 7; return (int)w + 1; }
static int normFirstDay(long long fd) {
    if (fd < 0 || fd > 7) errBadCall();
    return fd == 0 ? g_loc.firstDay : (int)fd;
}
static int weekdayFrom(long day, int firstDay) { return (weekdayOf(day) - firstDay + 7) % 7 + 1; }
// Week of the year, for DatePart("ww"). firstWeek: 1 the week holding 1 January,
// 2 the first week with at least four days, 3 the first full week.
static int weekOfYear(long day, int firstDay, int firstWeek) {
    // Windows, and VBScript with it, has a known mistake here (KB 200299): with "first four
    // days" 29 December 2003 is in week 53 there, and the six days after it are in week 1.
    int y = dateParts((double)day).y;
    for (int yy = y + 1; yy >= y - 1; --yy) {
        if (yy < 100 || yy > 9999) continue;
        long jan1 = dayNumber(yy, 1, 1);
        long start = jan1 - (weekdayFrom(jan1, firstDay) - 1);       // first day of the week holding 1 Jan
        long inYear = 7 - (jan1 - start);
        if (firstWeek == 2 && inYear < 4) start += 7;
        if (firstWeek == 3 && inYear < 7) start += 7;
        if (firstWeek == 1 && yy == y + 1) continue;                 // 31 December stays in its own year
        if (day >= start) return (int)((day - start) / 7) + 1;
    }
    return 1;
}

// ----------------------------------------------------------- Value coercions
double Value::toDouble() const {
    switch (type) {
        case Type::Empty:    return 0.0;
        case Type::Null:     errNull();
        case Type::Bool:     return b ? -1.0 : 0.0;
        case Type::Int:      return (double)i;
        case Type::Int64:    return (double)i64;
        case Type::Currency: return (double)i64 / 10000.0;
        case Type::Date:
        case Type::Double:   return d;
        case Type::String: {
            double v; int e = parseNumber(s(), v);
            if (e == 6) errOverflow();
            if (e) raiseErr(13, "Type mismatch: '" + s() + "'");
            return v;
        }
        case Type::Object:   if (!ref) raiseErr(91, "Object variable not set"); errMember("");
        case Type::Missing:
        case Type::Array:    errMismatch();
    }
    return 0.0;
}
static long long doubleToI64(double v) {
    double r = roundHalfEven(v);
    if (!(r >= -9223372036854775808.0 && r < 9223372036854775808.0)) errOverflow();
    return (long long)r;
}
long long Value::toI64() const {
    switch (type) {
        case Type::Int:   return i;
        case Type::Int64: return i64;                  // exact, no detour through double
        case Type::Bool:  return b ? -1 : 0;
        case Type::Empty: return 0;
        case Type::Currency: {
            long long q = i64 / 10000, r = i64 % 10000;    // half to even, exactly
            long long a = r < 0 ? -r : r;
            if (a > 5000 || (a == 5000 && (q & 1))) q += (i64 < 0) ? -1 : 1;
            return q;
        }
        default: return doubleToI64(toDouble());
    }
}
int32_t Value::toLong() const {
    long long v = toI64();
    if (v < INT32_MIN || v > INT32_MAX) errOverflow();
    return (int32_t)v;
}
bool Value::toBool() const {
    switch (type) {
        case Type::Empty:    return false;
        case Type::Null:     errNull();
        case Type::Bool:     return b;
        case Type::Int:      return i != 0;
        case Type::Int64:
        case Type::Currency: return i64 != 0;
        case Type::Date:
        case Type::Double:   return d != 0.0;
        case Type::String: {
            std::string t = toLower(s());
            if (t == "true" || t == "#true#")   return true;
            if (t == "false" || t == "#false#") return false;
            return toDouble() != 0.0;
        }
        case Type::Object:   if (!ref) raiseErr(91, "Object variable not set"); errMember("");
        case Type::Missing:
        case Type::Array:    errMismatch();
    }
    return false;
}
std::string Value::toStr() const {
    switch (type) {
        case Type::Empty:    return "";
        case Type::Null:     errNull();
        case Type::Bool:     return b ? "True" : "False";
        case Type::Int:      return std::to_string(i);
        case Type::Int64:    return std::to_string(i64);
        case Type::Currency: return currencyToStr(i64);
        case Type::Date:     return dateToDisplayString(d);
        case Type::Double:   return single ? numToStrPrec(d, 7) : numToStr(d);
        case Type::String:   return s();
        case Type::Object:   if (!ref) raiseErr(91, "Object variable not set"); errMember("");
        case Type::Missing:
        case Type::Array:    errMismatch();
    }
    return "";
}
bool Value::looksNumeric() const {
    switch (type) {
        case Type::Empty: case Type::Bool: case Type::Int: case Type::Int64:
        case Type::Currency: case Type::Double: return true;
        case Type::String: { double v; return parseNumber(s(), v) == 0; }
        default: return false;
    }
}
std::string Value::typeNameStr() const {
    switch (type) {
        case Type::Empty:    return "Empty";
        case Type::Null:     return "Null";
        case Type::Bool:     return "Boolean";
        case Type::Int:      return isub == ISub::Integer ? "Integer" : (isub == ISub::Byte ? "Byte" : "Long");
        case Type::Int64:    return "LongLong";
        case Type::Currency: return "Currency";
        case Type::Date:     return "Date";
        case Type::Double:   return single ? "Single" : "Double";
        case Type::String:   return "String";
        case Type::Array: {                                          // only an array from COM can be anything but Variant()
            static const char* const names[] = {"Integer","Long","Single","Double","Currency","Date","String","Object","Error","Boolean"};
            const int e = arrRaw()->bytes ? 17 : arrRaw()->elem;
            return std::string(e == 17 ? "Byte" : e >= 2 && e <= 11 ? names[e - 2] : "Variant") + "()";
        }
        case Type::Object:   return ref ? obj()->typeName() : "Nothing";
        case Type::Missing:  return "Error";
    }
    return "Empty";
}
int Value::varType() const {
    switch (type) {
        case Type::Empty:    return 0;
        case Type::Null:     return 1;
        case Type::Int:      return isub == ISub::Integer ? 2 : (isub == ISub::Byte ? 17 : 3);
        case Type::Int64:    return 20;          // as VBA reports for a LongLong
        case Type::Currency: return 6;
        case Type::Date:     return 7;
        case Type::Double:   return single ? 4 : 5;
        case Type::String:   return 8;
        case Type::Object:   return 9;
        case Type::Missing:  return 10;
        case Type::Bool:     return 11;
        case Type::Array:    return 8192 + (arrRaw()->bytes ? 17 : arrRaw()->elem);
    }
    return 0;
}
// Put a value into a variable or array element.
static void storeValue(Value& dst, const Value& src) { dst = src; dst.fixed = false; }
static void storeValue(Value& dst, Value&& src)      { dst = std::move(src); dst.fixed = false; }

// Any value to a date serial: a number is one already, a string is parsed.
static double toDateSerial(const Value& v) {
    double r;
    if (v.isString()) {
        const int e = osParseDate(v.s(), false, r);
        if (e == 6) errOverflow();
        // "43894" is a serial as well.
        if (e && !(parseNumber(v.s(), r) == 0 && r >= kMinDate && r < kMaxDate)) raiseErr(13, "Type mismatch: '" + v.s() + "'");
    } else r = v.toDouble();
    if (!(r >= kMinDate && r < kMaxDate)) errOverflow();
    return r;
}

// ================================================================== LEXER
enum class Tok : unsigned char {
    End, Eol, Colon, Ident, Number, String, DateLit,
    Plus, Minus, Star, Slash, Backslash, Caret, Amp,
    Eq, Ne, Lt, Gt, Le, Ge, LParen, RParen, Comma, Dot,
    Odd                       // a sign that fits nowhere: ! ; and a lone #
};
struct Token {
    Tok  kind = Tok::End;
    bool bracketed = false;   // [ident]: a literal identifier, never a keyword
    bool gap = false;         // whitespace (or a line continuation) before it
    int  line = 1, col = 1;
    size_t off = 0, end = 0;  // where it stands in the text
    std::string text, lower;  // identifiers; `text` also holds string and date contents
    Value num;                // Number
};

[[noreturn]] static void compileErr(long num, const std::string& msg, int line, int col, int file) {
    AmberError e(num, msg, "Amber compilation error");
    e.line = line; e.col = col; e.file = file;
    throw e;
}

// Integers keep the narrowest type that holds them, as VBScript types literals.
// Its ladder is Integer, Long, Double; Amber adds LongLong before Double, so
// large whole numbers never lose digits.
static Value intLadder(long long r, bool narrow) {
    if (narrow && r >= -32768 && r <= 32767)     return Value::int16((int16_t)r);
    if (r >= INT32_MIN && r <= INT32_MAX)        return Value::integer((int32_t)r);
    return Value::big(r);
}

class Lexer {
    const std::string& src;
    int    file;
    size_t pos = 0;
    int    line = 1;
    size_t lineStart = 0;
    Token  t;                 // the token being built
    bool   continued = false; // did the last skipInline() pass a line continuation?
public:
    Lexer(const std::string& s, int fileIndex) : src(s), file(fileIndex) {}

    std::vector<Token> tokenize() {
        std::vector<Token> out;
        out.reserve(src.size() / 5 + 8);
        if (src.compare(0, 3, "\xEF\xBB\xBF") == 0 || src.compare(0, 3, "\xEF\xBF\xBE") == 0) lineStart = pos = 3;     // a byte order mark
        while (true) {
            bool gap = skipInline();
            // A dot that starts a continued line belongs to the name before it.
            if (continued && pos < src.size() && src[pos] == '.') gap = false;
            t = Token(); t.gap = gap; t.line = line; t.col = (int)(pos - lineStart) + 1; t.off = t.end = pos;
            if (pos >= src.size()) { out.push_back(t); return out; }
            char c = src[pos];
            if (c == '\'') { skipComment(); continue; }
            if (c == '\n' || c == '\r') { newline(); t.kind = Tok::Eol; emit(out); continue; }
            if (isAlphaC(c) || (c == '_' && pos + 1 < src.size() && isIdentC(src[pos + 1]))) {
                size_t a = pos;
                while (pos < src.size() && isIdentC(src[pos])) ++pos;
                t.kind = Tok::Ident; t.text = src.substr(a, pos - a); t.lower = toLower(t.text);
                bool afterDot = !out.empty() && out.back().kind == Tok::Dot;
                if (t.lower == "rem" && !afterDot) { skipComment(); continue; }
                emit(out);
                continue;
            }
            if (c == '[') {                       // [any text] is a name, even a keyword
                size_t e = pos + 1;
                while (e < src.size() && src[e] != ']' && src[e] != '\n' && src[e] != '\r') ++e;
                if (e >= src.size() || src[e] != ']') { pos = e; fail(1007, "Expected ']'"); }
                t.kind = Tok::Ident; t.text = src.substr(pos + 1, e - pos - 1); t.lower = toLower(t.text);
                t.bracketed = true; pos = e + 1;
                emit(out);
                continue;
            }
            if (isDigitC(c) || (c == '.' && pos + 1 < src.size() && isDigitC(src[pos + 1]) && !memberDot(out))) {
                readNumber(); emit(out); continue;
            }
            if (c == '&' && readRadix(out)) { emit(out); continue; }
            if (c == '"') { readString(); emit(out); continue; }
            if (c == '#') {
                size_t e = pos + 1;
                while (e < src.size() && src[e] != '#' && src[e] != '\n' && src[e] != '\r') ++e;
                if (e >= src.size() || src[e] != '#') { t.kind = Tok::Odd; ++pos; emit(out); continue; }
                t.kind = Tok::DateLit; t.text = src.substr(pos + 1, e - pos - 1); pos = e + 1;
                emit(out);
                continue;
            }
            char n = pos + 1 < src.size() ? src[pos + 1] : '\0';
            int len = 1;
            switch (c) {
                case ':':  t.kind = Tok::Colon; break;
                case '+':  t.kind = Tok::Plus; break;
                case '-':  t.kind = Tok::Minus; break;
                case '*':  t.kind = Tok::Star; break;
                case '/':  t.kind = Tok::Slash; break;
                case '\\': t.kind = Tok::Backslash; break;
                case '^':  t.kind = Tok::Caret; break;
                case '&':  t.kind = Tok::Amp; break;
                case '(':  t.kind = Tok::LParen; break;
                case ')':  t.kind = Tok::RParen; break;
                case ',':  t.kind = Tok::Comma; break;
                case '.':  t.kind = Tok::Dot; break;
                case '!': case ';': t.kind = Tok::Odd; break;
                // VBScript accepts the two-character comparisons either way round.
                case '=':
                    if (n == '<')      { t.kind = Tok::Le; len = 2; }
                    else if (n == '>') { t.kind = Tok::Ge; len = 2; }
                    else t.kind = Tok::Eq;
                    break;
                case '<':
                    if (n == '>')      { t.kind = Tok::Ne; len = 2; }
                    else if (n == '=') { t.kind = Tok::Le; len = 2; }
                    else t.kind = Tok::Lt;
                    break;
                case '>':
                    if (n == '=')      { t.kind = Tok::Ge; len = 2; }
                    else if (n == '<') { t.kind = Tok::Ne; len = 2; }
                    else t.kind = Tok::Gt;
                    break;
                default: {
                    size_t k = pos; std::string ch;
                    utf8Append(ch, utf8Next(src, k));
                    fail(1032, "Invalid character '" + ch + "'");
                }
            }
            pos += (size_t)len;
            emit(out);
        }
    }
private:
    void emit(std::vector<Token>& out) { t.end = pos; out.push_back(std::move(t)); }
    [[noreturn]] void fail(long num, const std::string& m) { compileErr(num, m, t.line, (int)(pos - lineStart) + 1, file); }
    void skipComment() { while (pos < src.size() && src[pos] != '\n' && src[pos] != '\r') ++pos; }
    void newline() {                             // \r\n, \n or a lone \r
        if (src[pos] == '\r' && pos + 1 < src.size() && src[pos + 1] == '\n') ++pos;
        ++pos; ++line; lineStart = pos;
    }
    // .5 is a number, but the dot in obj.5 or )(.5 after a name is not.
    static bool memberDot(const std::vector<Token>& out) {
        if (out.empty()) return false;
        Tok k = out.back().kind;
        return k == Tok::RParen;
    }
    // Moves p past a blank: a space, a tab, or one of the odd spaces that come along
    // with text copied from a web page.
    bool blankAt(size_t& p) const {
        if (p >= src.size()) return false;
        const unsigned char c = (unsigned char)src[p];
        if (c == ' ' || c == '\t' || c == '\f' || c == '\v') { ++p; return true; }
        if (c < 0xC2) return false;
        size_t q = p; const unsigned long u = utf8Next(src, q);
        if (u != 0xA0 && (u < 0x2000 || u > 0x200B) && u != 0x202F && u != 0x205F && u != 0x3000) return false;
        p = q; return true;
    }
    // Skip blanks and "_" line continuations; true if anything was skipped.
    bool skipInline() {
        size_t start = pos;
        continued = false;
        while (pos < src.size()) {
            if (blankAt(pos)) continue;
            if (src[pos] == '_') {
                size_t q = pos + 1;
                while (blankAt(q)) {}
                if (q < src.size() && (src[q] == '\n' || src[q] == '\r')) { pos = q; newline(); continued = true; continue; }
            }
            break;
        }
        return pos != start;
    }
    // Words that may follow a number without a space, as in "If x = 1Then".
    static bool followsNumber(const std::string& w) {
        static const std::set<std::string> ok = {"then","to","step","and","or","xor","eqv","imp","mod","is","else","elseif","end","rem"};
        return ok.count(toLower(w)) != 0;
    }
    // Could the last token be the left side of an operator?
    static bool endsOperand(const std::vector<Token>& out) {
        if (out.empty()) return false;
        Tok k = out.back().kind;
        return k == Tok::Number || k == Tok::String || k == Tok::DateLit || k == Tok::RParen || (k == Tok::Ident && !isOperatorWord(out.back()));
    }
    static bool isOperatorWord(const Token& w) {
        static const std::set<std::string> ops = {"and","or","xor","eqv","imp","mod","is","not","then","else","to","step","if","elseif","while","until","case","call","in","return"};
        return !w.bracketed && ops.count(w.lower) != 0;
    }
    // &HFF, &O17 or &17 (octal as well), with an optional & suffix (which makes it a
    // Long). Returns false when this & is the operator, as in  "a" &Hex(5).
    bool readRadix(const std::vector<Token>& out) {
        if (pos + 1 >= src.size()) return false;
        char k = (char)std::tolower((unsigned char)src[pos + 1]);
        size_t a = pos + 2;
        if (isDigitC(k)) { if (endsOperand(out)) return false; k = 'o'; a = pos + 1; }
        else if (k != 'h' && k != 'o') return false;
        size_t e = a;
        unsigned long long v = 0;
        for (; e < src.size(); ++e) {
            char c = (char)std::tolower((unsigned char)src[e]);
            int dg = isDigitC(c) ? c - '0' : (c >= 'a' && c <= 'f') ? c - 'a' + 10 : 99;
            if (dg >= (k == 'h' ? 16 : 8)) break;
            if (v >> (k == 'h' ? 60 : 61)) fail(1002, "Syntax error");
            v = v * (k == 'h' ? 16u : 8u) + (unsigned)dg;
        }
        if (e < src.size() && isIdentC(src[e])) {
            if (k == 'o' && isDigitC(src[e])) { if (e > a || a == pos + 1 || !endsOperand(out)) fail(1002, "Syntax error"); return false; }
            size_t w = e; while (w < src.size() && isIdentC(src[w])) ++w;
            if (e == a || !followsNumber(src.substr(e, w - e))) return false;
        }
        if (e == a) return false;
        bool asLong = false;
        if (e < src.size() && src[e] == '&') {
            size_t q = e + 1;
            char n = q < src.size() ? src[q] : '\0';
            if (n != '"' && n != '(' && !isIdentC(n) && n != '[') { asLong = true; ++e; }
        }
        t.kind = Tok::Number;
        // Up to 16 bits are read as an Integer and up to 32 as a Long, both signed:
        // &HFFFF is -1, while &HFFFF& is 65535. The value then decides the type.
        if (v > 0xFFFFFFFFULL) t.num = Value::big((long long)v);
        else {
            int32_t x = v <= 0xFFFF && !asLong ? (int16_t)(uint16_t)v : (int32_t)(uint32_t)v;
            t.num = x > -32768 && x <= 32767 ? Value::int16((int16_t)x) : Value::integer(x);
        }
        pos = e;
        return true;
    }
    void readNumber() {
        t.kind = Tok::Number;
        size_t a = pos;
        bool isFloat = false;
        while (pos < src.size() && isDigitC(src[pos])) ++pos;
        if (pos < src.size() && src[pos] == '.') {
            isFloat = true; ++pos;
            while (pos < src.size() && isDigitC(src[pos])) ++pos;
        }
        if (pos < src.size() && (src[pos] == 'e' || src[pos] == 'E')) {
            size_t q = pos + 1;
            if (q < src.size() && (src[q] == '+' || src[q] == '-')) ++q;
            if (q < src.size() && isDigitC(src[q])) {
                isFloat = true; pos = q;
                while (pos < src.size() && isDigitC(src[pos])) ++pos;
            }
        }
        if (pos < src.size() && (src[pos] == 'e' || src[pos] == 'E')) {         // 1Else is fine, 1e and 1ex are not
            size_t e = pos; while (e < src.size() && isIdentC(src[e])) ++e;
            if (!followsNumber(src.substr(pos, e - pos))) { ++pos; fail(1031, "Invalid number"); }
        }
        std::string n = src.substr(a, pos - a);
        if (!isFloat) {
            long long v = 0; bool big = false;
            for (char c : n) { if (v > (LLONG_MAX - (c - '0')) / 10) { big = true; break; } v = v * 10 + (c - '0'); }
            if (!big) { t.num = intLadder(v, true); return; }
        }
        double d = std::strtod(n.c_str(), nullptr);
        if (!std::isfinite(d)) fail(1031, "Invalid number");
        t.num = Value::number(d);
    }
    void readString() {
        t.kind = Tok::String;
        ++pos;
        while (true) {
            size_t a = pos;
            while (pos < src.size() && src[pos] != '"' && src[pos] != '\n' && src[pos] != '\r') ++pos;
            t.text.append(src, a, pos - a);
            if (pos >= src.size() || src[pos] != '"') fail(1033, "Unterminated string constant");
            ++pos;
            if (pos < src.size() && src[pos] == '"') { t.text += '"'; ++pos; continue; }   // "" is one quote
            return;
        }
    }
};

// =================================================================== AST
enum class Op : unsigned char {
    None, Add, Sub, Mul, Div, IDiv, Mod, Pow, Concat,
    Eq, Ne, Lt, Gt, Le, Ge, Is, IsNot, And, Or, Xor, Eqv, Imp, Neg, Not
};
struct Expr; struct Stmt; struct Sym; struct ClassInfo; struct Proc;
using ExprP = std::shared_ptr<Expr>;
using StmtP = std::shared_ptr<Stmt>;
using ProcP = std::shared_ptr<Proc>;
using LocalProcs = std::unordered_map<std::string, ProcP>;
using Block = std::vector<StmtP>;

struct Expr {
    enum K : unsigned char { Lit, Var, Me, Unary, Binary, Index, Member, New, Omitted } k;
    Op   op = Op::None;
    bool paren = false;              // written in parentheses: passed ByVal
    bool dyn = false;                // from Execute/Eval inside a procedure: locals by name
    bool defined = false;            // the name in a Const line: that constant has its value
    bool strict = false;             // written under Option Explicit
    int  slot = -1;                  // local variable of the enclosing procedure
    Sym* sym = nullptr;              // the same name in the global symbol table
    Value lit;
    std::string name, lname;         // variable, member or class name
    ExprP a, b;                      // operands; Index and Member: a is the target
    std::vector<ExprP> args;         // Index
    const ClassInfo* clsSeen = nullptr;   // cache: what `name` means inside that class
    int  member = -1;
    explicit Expr(K kind) : k(kind) {}
    // A sum of 20,000 terms is a chain 20,000 deep: take it apart in a loop.
    ~Expr() { for (ExprP x = std::move(a); x && x.use_count() == 1; ) { ExprP y = std::move(x->a); x = std::move(y); } }
};

struct Param { std::string name; bool byVal = false; int slot = -1; };

// One "Case" label: a value, "Is <op> value" or "lo To hi" (the last two are
// extensions; VBScript only knows value lists).
struct CaseTest { enum K { Val, Is, Range } k = Val; ExprP e1, e2; Op op = Op::Eq; };
struct CaseClause { std::vector<CaseTest> tests; bool isElse = false; Block body; };
struct VarDecl  { ExprP var; bool isArray = false; std::vector<ExprP> dims; };

// The compiled form of a Sub, Function or Property.
struct Proc {
    enum K : unsigned char { Sub, Function, PropGet, PropLet, PropSet } kind = Sub;
    std::string name, lname;
    bool isPrivate = false, isDefault = false;
    std::vector<Param> params;
    Block body;
    // Every name used in the body has a slot. Declared ones (parameters, Dim,
    // the function's own name) are local from the start; any other only becomes
    // a local when it is assigned and nothing outside carries that name.
    std::vector<std::string> slotName;
    std::vector<unsigned char> declared;
    std::unordered_map<std::string, int> slotOf;
    std::vector<std::pair<ExprP, ExprP>> consts;      // its constants, known from the first line on
    int retSlot = -1;                // where a Function or Property Get leaves its result
    std::weak_ptr<LocalProcs> home;  // made by Execute inside a procedure: together with these
    bool returnsValue() const { return kind == Function || kind == PropGet; }
    int slot(const std::string& lname_) {
        auto it = slotOf.find(lname_);
        if (it != slotOf.end()) return it->second;
        int n = (int)slotName.size();
        slotOf.emplace(lname_, n); slotName.push_back(lname_); declared.push_back(0);
        return n;
    }
};

// A script class.
struct ClassMember {
    enum K : unsigned char { Field, Method, Property, Constant } k = Field;
    bool  isPrivate = false;
    int   field = -1;                // Field: index into the instance
    VarDecl decl;                    // Field: array bounds, if any
    ExprP value;                     // Constant
    ProcP method, get, let, setp;
    std::string name;
    // Which Property Let or Set takes a value. An object goes to the only one there is, with
    // or without the word Set. (VBScript: error 438.)
    const ProcP& setter(bool isSet, bool object) const {
        const ProcP& f = isSet ? setp : let;
        return f || !object ? f : isSet ? let : setp;
    }
};
struct ClassInfo {
    std::string name;
    std::vector<ClassMember> members;
    std::unordered_map<std::string, int> index;     // lower-case name -> members
    int nFields = 0, defaultMember = -1;
    ProcP initialize, terminate;
    int find(const std::string& lname) const { auto it = index.find(lname); return it == index.end() ? -1 : it->second; }
};

struct Stmt {
    enum K : unsigned char {
        DimS, ReDimS, ConstS, Assign, SetAssign, CallS, IfS, ForS, ForEachS, DoLoopS,
        WhileS, SelectS, WithS, ExitS, OnErrorS, MidS, OptionS, NopS
    } k;
    int line = 0, col = 0, file = 0;
    std::vector<VarDecl> decls;      // Dim, ReDim
    bool  preserve = false;
    std::vector<std::pair<ExprP, ExprP>> consts;
    ExprP target, value;             // assignment; For: loop variable; Mid statement
    ExprP cond;                      // If, While, Do
    Block body, elseBody;
    std::vector<std::pair<ExprP, Block>> elifs;
    std::vector<std::pair<int, int>> pos2;            // line and column of each ElseIf, or of Loop
    ExprP fromE, toE, stepE;         // For
    ExprP coll;                      // For Each, With, Select
    int   testPos = 0;               // Do: 0 none, 1 before the body, 2 after it
    bool  isUntil = false;
    std::vector<CaseClause> cases;
    ExprP callee;                    // CallS
    std::vector<ExprP> callArgs;     // CallS, Erase, Mid
    unsigned char exitWhat = 0;      // a Flow value
    bool  resumeNext = false;        // OnErrorS
    explicit Stmt(K kind) : k(kind) {}
};

// ------------------------------------------------------------ symbol table
struct Builtin;
// Everything a name can mean at script level. There is one Sym per distinct
// name and it never moves, so the syntax tree can point straight at it.
struct Sym {
    std::string name, lname;
    Value v;                         // a global variable (or constant) ...
    bool  live = false;              // ... once it exists
    bool  isConst = false;
    ProcP proc;                      // a Sub or Function
    std::shared_ptr<ClassInfo> cls;  // a Class
    const Builtin* bi = nullptr;     // a built-in function
    bool  hasConst = false;          // a built-in constant; scripts may reuse the name
    Value bconst;
};
class SymTab {
    std::unordered_map<std::string, std::unique_ptr<Sym>> m;
    std::vector<std::unique_ptr<Sym>> hidden;
public:
    std::vector<Sym*> order;         // globals in the order they came into being
    Sym* of(const std::string& lname, const std::string& name) {
        auto& p = m[lname];
        if (!p) { p.reset(new Sym()); p->name = name; p->lname = lname; }
        return p.get();
    }
    // A Dim in code that arrives later (ExecuteGlobal) hides a constant of that
    // name; the code that came before keeps using the constant.
    void hideConst(const std::string& lname) {
        auto it = m.find(lname);
        if (it == m.end() || !it->second->live || !it->second->isConst) return;
        std::unique_ptr<Sym> y(new Sym());
        y->name = it->second->name; y->lname = lname;
        hidden.push_back(std::move(it->second));
        it->second = std::move(y);
    }
    void makeLive(Sym* y) { if (!y->live) { y->live = true; order.push_back(y); } }
};

// The result of parsing one script text.
struct Program {
    Block body;
    std::vector<ProcP> procs;
    std::vector<std::shared_ptr<ClassInfo>> classes;
    std::vector<ExprP> dims;                          // names declared by Dim at this level
    std::vector<std::pair<ExprP, ExprP>> consts;      // constants at this level
    std::unordered_map<std::string, char> kinds;      // what a name at this level is: v, c, p or k (a class)
};

// Non-local control flow: what a statement did besides completing normally.
enum class Flow : unsigned char { Normal, ExitFor, ExitDo, ExitProc };

// Include "file": relative to the including file. A file next to it is found
// even when the script names a sub-folder that is not there, so a set of
// examples keeps working after it was unpacked into one folder.
static std::string includePath(const std::string& rel0, const std::string& baseDir) {
    std::string rel = osPath(rel0);
    std::error_code ec;
    std::string p = path::absolute(baseDir.empty() || path::rootLen(rel) ? rel : path::join(baseDir, rel));
    if (!baseDir.empty() && !fs::exists(U8(p), ec)) {
        std::string q = path::absolute(path::join(baseDir, path::fileName(rel)));
        if (fs::exists(U8(q), ec)) return q;
    }
    return p;
}
static std::string includeKey(const std::string& path) {
#ifdef _WIN32
    return toLower(path);
#else
    return path;
#endif
}
static bool definesInclude(const std::vector<Token>& t) {            // the script has its own Sub Include
    for (size_t i = 0; i + 1 < t.size(); ++i)
        if (t[i].kind == Tok::Ident && (t[i].lower == "sub" || t[i].lower == "function") &&
            t[i + 1].kind == Tok::Ident && t[i + 1].lower == "include") return true;
    return false;
}

// ================================================================== PARSER
class Parser {
public:
    struct Env {
        SymTab* syms = nullptr;
        std::vector<std::string>* files = nullptr;    // names of the source files, for messages
        std::set<std::string>* included = nullptr;    // canonical paths already included
        std::string baseDir;
        int  file = 0;
        bool dynamic = false;                         // Execute/Eval inside a procedure
        bool allowInclude = true;
        bool strict = false;                          // Option Explicit: for this text and what it includes
    };
private:
    std::vector<Token> t;
    size_t p = 0;
    Env    env;
    Program* prog = nullptr;
    Proc*  proc = nullptr;            // the procedure being parsed
    bool   inClass = false;
    bool   userInclude = false;       // the script has its own Sub Include
    int    forDepth = 0, doDepth = 0, depth = 0;
public:
    Parser(std::vector<Token> toks, Env e) : t(std::move(toks)), env(std::move(e)) {
        userInclude = definesInclude(t);
    }
    void parseProgram(Program& out) {
        prog = &out;
        parseBlock(out.body);
        strayWord();
    }
    // A block ended with a word that closes nothing.
    void strayWord() {
        if (is(Tok::End)) return;
        if (isKw("loop")) err(1038, "'loop' without 'do'");
        if (isKw("next")) err(1055, "Unexpected 'Next'");
        err(1024, "Expected statement");
    }
    ExprP parseSingleExpr() {                         // Eval
        while (is(Tok::Eol) || is(Tok::Colon)) adv();
        ExprP e = parseExpr();
        while (is(Tok::Eol) || is(Tok::Colon)) adv();
        if (!is(Tok::End)) err(1025, "Expected end of statement");
        return e;
    }
private:
    // ---- token helpers ----
    const Token& cur() const { return t[p]; }
    const Token& peek(size_t n = 1) const { return t[std::min(p + n, t.size() - 1)]; }
    void adv() { if (p + 1 < t.size()) ++p; }
    bool is(Tok k) const { return cur().kind == k; }
    static bool isWord(const Token& k, const char* w) { return k.kind == Tok::Ident && !k.bracketed && k.lower == w; }
    bool isKw(const char* w) const { return isWord(cur(), w); }
    bool peekKw(const char* w) const { return isWord(peek(), w); }
    [[noreturn]] void err(long num, const std::string& m) { compileErr(num, m, cur().line, cur().col, env.file); }
    [[noreturn]] void errAt(size_t tok, long num, const std::string& m) { compileErr(num, m, t[tok].line, t[tok].col, env.file); }
    // At script level a name cannot be a variable and a procedure at the same time, and so on.
    void claim(const std::string& lname, char kind, size_t at) {
        if (proc || inClass || env.dynamic) return;
        char& k = prog->kinds[lname];
        if (k && (k != kind || kind == 'c')) errAt(at, 1041, "Name redefined");
        k = kind;
    }
    void expect(Tok k, long num, const char* what) { if (!is(k)) err(num, std::string("Expected ") + what); adv(); }
    void expectKw(const char* w, long num, const char* shown) { if (!isKw(w)) err(num, std::string("Expected '") + shown + "'"); adv(); }
    bool atSep() const { return is(Tok::Eol) || is(Tok::Colon) || is(Tok::End); }
    void skipSeps() { while (is(Tok::Eol) || is(Tok::Colon)) adv(); }
    void endOfStatement() { if (!atSep()) err(1025, "Expected end of statement"); }

    struct Deeper {                                   // nesting guard
        Parser& q;
        explicit Deeper(Parser& x) : q(x) { ++q.depth; stackCheck(); }
        ~Deeper() { --q.depth; }
    };

    // Words with a meaning of their own in the grammar; not usable as a name
    // unless written [like this].
    static bool isReserved(const std::string& w) {
        static const std::set<std::string> r = {
            "and","byref","byval","call","case","class","const","dim","do","each","else","elseif","empty",
            "end","eqv","exit","false","for","function","if","imp","in","is","let","loop","me","mod","new",
            "next","not","nothing","null","on","option","or","preserve","private","public","redim","resume",
            "select","set","sub","then","to","true","until","wend","while","with","xor"};
        return r.count(w) != 0;
    }
    bool canStartExpr() const {
        switch (cur().kind) {
            case Tok::Number: case Tok::String: case Tok::DateLit: case Tok::LParen:
            case Tok::Minus: case Tok::Plus: case Tok::Dot: return true;
            case Tok::Ident:
                if (cur().bracketed || !isReserved(cur().lower)) return true;
                return isKw("not") || isKw("new") || isKw("nothing") || isKw("empty") || isKw("null") ||
                       isKw("true") || isKw("false") || isKw("me");
            default: return false;
        }
    }
    // Keywords that close a block. Which one is right is for the caller to say.
    bool atBlockEnd() const {
        if (!is(Tok::Ident) || cur().bracketed) return false;
        const std::string& w = cur().lower;
        return w == "end" || w == "else" || w == "elseif" || w == "loop" || w == "next" || w == "wend" || w == "case";
    }
    std::string ident() {
        if (!is(Tok::Ident) || (!cur().bracketed && isReserved(cur().lower))) err(1010, "Expected identifier");
        std::string s = cur().text; adv(); return s;
    }
    std::string memberName() {                        // after a dot, any word is a name
        if (!is(Tok::Ident)) err(1010, "Expected identifier");
        std::string s = cur().text; adv(); return s;
    }

    // ---- nodes ----
    ExprP mkVar(const std::string& name) {
        auto e = std::make_shared<Expr>(Expr::Var);
        e->strict = env.strict;
        e->name = name; e->lname = toLower(name);
        e->sym = env.syms->of(e->lname, name);
        if (proc) e->slot = proc->slot(e->lname);
        else e->dyn = env.dynamic;
        return e;
    }
    static ExprP mkLit(Value v) { auto e = std::make_shared<Expr>(Expr::Lit); e->lit = std::move(v); return e; }
    static ExprP mkOmitted() { return std::make_shared<Expr>(Expr::Omitted); }
    static ExprP mkUnary(Op op, ExprP a) { auto e = std::make_shared<Expr>(Expr::Unary); e->op = op; e->a = std::move(a); return e; }
    static ExprP mkBinary(Op op, ExprP a, ExprP b) {
        auto e = std::make_shared<Expr>(Expr::Binary); e->op = op; e->a = std::move(a); e->b = std::move(b); return e;
    }
    static ExprP mkMember(ExprP a, std::string n) {
        auto e = std::make_shared<Expr>(Expr::Member); e->a = std::move(a); e->lname = toLower(n); e->name = std::move(n); return e;
    }
    static ExprP mkIndex(ExprP a, std::vector<ExprP> args) {
        auto e = std::make_shared<Expr>(Expr::Index); e->a = std::move(a); e->args = std::move(args); return e;
    }
    StmtP mk(Stmt::K k) {
        auto s = std::make_shared<Stmt>(k);
        s->line = cur().line; s->col = cur().col; s->file = env.file;
        return s;
    }
    void declareLocal(const ExprP& v) { if (proc && v->slot >= 0) proc->declared[(size_t)v->slot] = 1; }

    // ---- statements ----
    void parseBlock(Block& out) {
        Deeper d(*this);
        while (true) {
            skipSeps();
            if (is(Tok::End) || atBlockEnd()) return;
            if (parseStatement(out) && !atBlockEnd()) endOfStatement();     // "x = 3 End If" is fine
        }
    }
    // The statements of a one-line If, up to Else, End If or the end of the line.
    void parseInline(Block& out) {
        Deeper d(*this);
        while (true) {
            while (is(Tok::Colon)) adv();
            if (is(Tok::Eol) || is(Tok::End) || atBlockEnd()) return;
            parseStatement(out);
            if (is(Tok::Colon)) continue;
            if (is(Tok::Eol) || is(Tok::End) || atBlockEnd()) return;
            err(1025, "Expected end of statement");
        }
    }
    // Parse one statement into `out`. Returns false when it already consumed
    // whatever ends it (declarations close with their own End line).
    bool parseStatement(Block& out) {
        if (is(Tok::Ident) && !cur().bracketed) {
            const std::string& w = cur().lower;
            switch (w[0]) {
                case 'c':
                    if (w == "call")  { out.push_back(parseCall()); return true; }
                    if (w == "const") { out.push_back(parseConst(false)); return true; }
                    if (w == "class") { parseClass(); return true; }
                    break;
                case 'd':
                    if (w == "dim")   { adv(); out.push_back(parseDim()); return true; }
                    if (w == "do")    { out.push_back(parseDo()); return true; }
                    if (w == "default" && (peekKw("property") || peekKw("function") || peekKw("sub"))) return parsePublicPrivate(out);
                    break;
                case 'e':
                    if (w == "exit")  { out.push_back(parseExit()); return true; }
                    break;
                case 'f':
                    if (w == "for")   { out.push_back(parseFor()); return true; }
                    if (w == "function") { parseProc(false, false); return true; }
                    break;
                case 'i':
                    if (w == "if")    { out.push_back(parseIf()); return true; }
                    if (w == "include" && !userInclude && peek().kind == Tok::String) { parseInclude(out); return true; }
                    break;
                case 'l':
                    if (w == "let")   { adv(); out.push_back(parseAssignOrCall()); return true; }
                    break;
                case 'o':
                    if (w == "on")    { out.push_back(parseOnError()); return true; }
                    if (w == "option") {
                        auto s = mk(Stmt::OptionS); adv();
                        if (!isKw("explicit")) err(1002, "Expected 'Explicit'");
                        adv(); env.strict = true; out.push_back(s); return true;
                    }
                    break;
                case 'p':
                    if (w == "public" || w == "private") return parsePublicPrivate(out);
                    if (w == "property" && (peekKw("get") || peekKw("let") || peekKw("set"))) { parseProperty(false, false); return true; }
                    break;
                case 'r':
                    if (w == "redim") { out.push_back(parseReDim()); return true; }
                    break;
                case 's':
                    if (w == "set")   { out.push_back(parseSet()); return true; }
                    if (w == "select") { out.push_back(parseSelect()); return true; }
                    if (w == "sub")   { parseProc(false, false); return true; }
                    if (w == "stop" && (peek().kind == Tok::Eol || peek().kind == Tok::Colon || peek().kind == Tok::End)) {
                        out.push_back(mk(Stmt::NopS)); adv(); return true;      // a breakpoint: nothing to break into
                    }
                    break;
                case 'w':
                    if (w == "while") { out.push_back(parseWhile()); return true; }
                    if (w == "with")  { out.push_back(parseWith()); return true; }
                    break;
                default: break;
            }
        }
        out.push_back(parseAssignOrCall());
        return true;
    }
    bool parsePublicPrivate(Block& out) {
        bool priv = isKw("private"), def = false;
        if (isKw("public") || isKw("private")) adv();
        // "Public Default" alone declares a variable of that name.
        if (isKw("default") && (peekKw("sub") || peekKw("function") || peekKw("property"))) {
            if (priv) err(1057, "'Default' specification must also specify 'Public'");
            adv(); def = true;
        }
        if (isKw("sub") || isKw("function")) { parseProc(priv, def); return true; }
        if (isKw("property") && (def || peekKw("get") || peekKw("let") || peekKw("set"))) { parseProperty(priv, def); return true; }
        if (isKw("const")) { out.push_back(parseConst(priv)); return true; }
        if (isKw("class")) { parseClass(); return true; }
        if (isKw("dim")) adv();
        out.push_back(parseDim());
        return true;
    }

    StmtP parseDim() {
        auto s = mk(Stmt::DimS);
        while (true) {
            VarDecl d;
            const size_t at = p;
            std::string nm = ident();
            if (inClass && !proc) {
                bool dup = cls->find(toLower(nm)) >= 0;
                for (const VarDecl& o : s->decls) dup = dup || o.var->lname == toLower(nm);
                if (dup) errAt(at, 1041, "Name redefined");
            }
            claim(toLower(nm), 'v', at);
            if (!proc && !inClass && !env.dynamic) env.syms->hideConst(toLower(nm));
            d.var = mkVar(nm);
            declareLocal(d.var);
            if (!proc && !inClass && !env.dynamic) prog->dims.push_back(d.var);
            if (is(Tok::LParen)) { d.isArray = true; d.dims = parseArgs(); noOmitted(d.dims); }
            s->decls.push_back(std::move(d));
            if (!is(Tok::Comma)) return s;
            adv();
        }
    }
    StmtP parseReDim() {
        auto s = mk(Stmt::ReDimS); adv();
        if (isKw("preserve")) { adv(); s->preserve = true; }
        while (true) {
            VarDecl d; d.isArray = true;
            d.var = mkVar(ident());
            while (is(Tok::Dot)) { adv(); d.var = mkMember(d.var, memberName()); }      // ReDim obj.items(5)
            if (!is(Tok::LParen)) err(1005, "Expected '('");
            d.dims = parseArgs(); noOmitted(d.dims);
            if (d.dims.empty()) err(1002, "Syntax error");
            s->decls.push_back(std::move(d));
            if (!is(Tok::Comma)) return s;
            adv();
        }
    }
    void noOmitted(const std::vector<ExprP>& v) { for (auto& e : v) if (e->k == Expr::Omitted) err(1002, "Syntax error"); }
    StmtP parseConst(bool) {
        auto s = mk(Stmt::ConstS); adv();
        while (true) {
            const size_t at = p;
            ExprP v = mkVar(ident());
            claim(v->lname, 'c', at);
            declareLocal(v);
            expect(Tok::Eq, 1011, "'='");
            ExprP x = parseExpr();
            s->consts.push_back({v, x});
            if (proc) proc->consts.push_back({v, x});
            else if (!inClass && !env.dynamic) prog->consts.push_back({v, x});
            if (!is(Tok::Comma)) return s;
            adv();
        }
    }
    StmtP parseSet() {
        auto s = mk(Stmt::SetAssign); adv();
        s->target = parsePostfix();
        if (s->target->k == Expr::Me) err(1037, "Invalid use of 'Me' keyword");
        if (s->target->k == Expr::New) err(1010, "Expected identifier");
        s->target->paren = false;                              // Set (x) = y is fine, Set 1 = y fails when it runs
        expect(Tok::Eq, 1011, "'='");
        s->value = parseExpr();
        return s;
    }
    StmtP parseCall() {
        auto s = mk(Stmt::CallS); adv();
        ExprP e = parsePostfix();
        if (e->k == Expr::Index) { s->callee = e->a; s->callArgs = e->args; }
        else s->callee = e;
        return s;
    }
    StmtP parseOnError() {
        auto s = mk(Stmt::OnErrorS); adv();
        expectKw("error", 1002, "Error");
        if (isKw("resume")) { adv(); expectKw("next", 1002, "Next"); s->resumeNext = true; }
        else {
            expectKw("goto", 1002, "GoTo");
            if (!is(Tok::Number) || cur().num.toI64() != 0) err(1002, "Expected 0");
            adv();
        }
        return s;
    }
    StmtP parseExit() {
        auto s = mk(Stmt::ExitS); adv();
        std::string w = is(Tok::Ident) ? cur().lower : std::string();
        Flow f = Flow::Normal;
        if (w == "for" && forDepth) f = Flow::ExitFor;
        else if (w == "do" && doDepth) f = Flow::ExitDo;
        else if (proc && ((w == "sub" && proc->kind == Proc::Sub) || (w == "function" && proc->kind == Proc::Function) ||
                          (w == "property" && proc->kind >= Proc::PropGet))) f = Flow::ExitProc;
        else if (!proc || (w != "sub" && w != "function" && w != "property")) err(1039, "Invalid 'exit' statement");
        else if (proc->kind == Proc::Sub) err(1016, "Expected 'Sub'");
        else if (proc->kind == Proc::Function) err(1015, "Expected 'Function'");
        else err(1050, "Expected 'Property'");
        adv();
        s->exitWhat = (unsigned char)f;
        return s;
    }
    StmtP parseIf() {
        auto s = mk(Stmt::IfS); adv();
        s->cond = parseExpr();
        expectKw("then", 1017, "Then");
        if (is(Tok::Eol)) {                                    // block form; "Then :" is a one-line If doing nothing
            parseBlock(s->body);
            while (isKw("elseif")) {
                s->pos2.push_back({cur().line, cur().col});
                adv();
                ExprP c = parseExpr();
                expectKw("then", 1017, "Then");
                s->elifs.push_back({c, Block()});
                parseBlock(s->elifs.back().second);
            }
            if (isKw("else")) { adv(); parseBlock(s->elseBody); }
            if (!isKw("end")) err(1014, "Expected 'End'");
            adv(); expectKw("if", 1012, "If");
            return s;
        }
        parseInline(s->body);
        while (isKw("elseif")) {
            s->pos2.push_back({cur().line, cur().col});
            adv();
            ExprP c = parseExpr();
            expectKw("then", 1017, "Then");
            s->elifs.push_back({c, Block()});
            parseInline(s->elifs.back().second);
        }
        if (isKw("else")) { adv(); parseInline(s->elseBody); }
        if (isKw("end") && peekKw("if")) { adv(); adv(); }
        return s;
    }
    void loopVar() { if (is(Tok::Dot) || is(Tok::LParen)) err(1040, "Invalid 'for' loop control variable"); }
    StmtP parseFor() {
        auto s = mk(Stmt::ForS); adv();
        ++forDepth;
        if (isKw("each")) {
            s->k = Stmt::ForEachS; adv();
            s->target = mkVar(ident());
            loopVar();
            expectKw("in", 1046, "In");
            s->coll = parseExpr();
        } else {
            s->target = mkVar(ident());
            loopVar();
            expect(Tok::Eq, 1011, "'='");
            s->fromE = parseExpr();
            expectKw("to", 1013, "To");
            s->toE = parseExpr();
            if (isKw("step")) { adv(); s->stepE = parseExpr(); }
        }
        endOfStatement();
        parseBlock(s->body);
        --forDepth;
        if (!isKw("next")) err(1020, "Expected 'Next'");
        adv();
        if (is(Tok::Ident) && !isReserved(cur().lower)) adv();   // "Next i", tolerated
        return s;
    }
    StmtP parseDo() {
        auto s = mk(Stmt::DoLoopS); adv();
        ++doDepth;
        if (isKw("while") || isKw("until")) { s->testPos = 1; s->isUntil = isKw("until"); adv(); s->cond = parseExpr(); }
        if (!atSep()) err(1028, "Expected 'While', 'Until' or end of statement");
        parseBlock(s->body);
        --doDepth;
        if (!isKw("loop")) err(1019, "Expected 'Loop'");
        s->pos2.push_back({cur().line, cur().col});
        adv();
        if (s->testPos == 0 && (isKw("while") || isKw("until"))) { s->testPos = 2; s->isUntil = isKw("until"); adv(); s->cond = parseExpr(); }
        return s;
    }
    StmtP parseWhile() {
        auto s = mk(Stmt::WhileS); adv();
        s->cond = parseExpr();
        endOfStatement();
        parseBlock(s->body);
        if (!isKw("wend")) err(1018, "Expected 'Wend'");
        adv();
        return s;
    }
    StmtP parseSelect() {
        auto s = mk(Stmt::SelectS); adv();
        expectKw("case", 1021, "Case");
        s->coll = parseExpr();
        endOfStatement();
        skipSeps();
        while (isKw("case")) {
            adv();
            CaseClause cc;
            if (isKw("else")) { adv(); cc.isElse = true; }
            else while (true) {
                CaseTest ct;
                if (isKw("is")) {
                    adv(); ct.k = CaseTest::Is;
                    switch (cur().kind) {
                        case Tok::Eq: ct.op = Op::Eq; break;  case Tok::Ne: ct.op = Op::Ne; break;
                        case Tok::Lt: ct.op = Op::Lt; break;  case Tok::Gt: ct.op = Op::Gt; break;
                        case Tok::Le: ct.op = Op::Le; break;  case Tok::Ge: ct.op = Op::Ge; break;
                        default: err(1002, "Expected comparison operator");
                    }
                    adv();
                    ct.e1 = parseConcat();
                } else {
                    ct.e1 = parseExpr();
                    if (isKw("to")) { adv(); ct.k = CaseTest::Range; ct.e2 = parseExpr(); }
                }
                cc.tests.push_back(ct);
                if (!is(Tok::Comma)) break;
                adv();
            }
            parseBlock(cc.body);
            s->cases.push_back(std::move(cc));
        }
        if (!isKw("end")) err(is(Tok::End) || !s->cases.empty() ? 1014 : 1002, "Expected 'End'");
        adv(); expectKw("select", 1022, "Select");
        return s;
    }
    StmtP parseWith() {
        auto s = mk(Stmt::WithS); adv();
        s->coll = parseExpr();
        endOfStatement();
        parseBlock(s->body);
        if (!isKw("end")) err(1014, "Expected 'End'");
        adv(); expectKw("with", 1029, "With");
        return s;
    }

    // Include "file": parsed right here, so its procedures, classes and
    // constants are known to the whole script.
    void parseInclude(Block& out) {
        if (proc || inClass || env.dynamic) err(1024, "Include is only allowed at the top level");
        adv();
        std::string rel = cur().text;
        std::string key = includePath(rel, env.baseDir);
        if (env.included->count(includeKey(key))) { adv(); return; }      // each file once
        std::string raw;
        if (!readFileBytes(key, raw)) err(53, "Include: cannot open file '" + rel + "'");
        adv();
        env.included->insert(includeKey(key));
        Env sub = env;
        sub.baseDir = path::parent(key);
        sub.file = (int)env.files->size();
        env.files->push_back(key);
        std::string text = decodeText(raw);
        Lexer lx(text, sub.file);
        Parser q(lx.tokenize(), sub);
        q.prog = prog;
        q.parseBlock(out);
        q.strayWord();
    }

    // ---- procedures and classes ----
    void parseParams(Proc& f) {
        if (!is(Tok::LParen)) return;
        adv();
        while (!is(Tok::RParen)) {
            Param pm;
            if (isKw("byval")) { adv(); pm.byVal = true; }
            else if (isKw("byref")) adv();
            else if (isKw("optional") && peek().kind == Tok::Ident) err(1010, "Expected identifier");
            size_t at = p;
            pm.name = ident();
            std::string low = toLower(pm.name);
            if (f.slotOf.count(low) || low == f.lname) errAt(at, 1041, "Name redefined");
            pm.slot = f.slot(low);
            f.declared[(size_t)pm.slot] = 1;
            if (is(Tok::LParen)) { adv(); expect(Tok::RParen, 1006, "')'"); }      // arr()
            f.params.push_back(pm);
            if (is(Tok::Comma)) { adv(); if (is(Tok::RParen)) err(1010, "Expected identifier"); continue; }
            if (!is(Tok::RParen)) err(1006, "Expected ')'");
        }
        adv();
    }
    void parseBody(Proc& f, const char* endWord, long endErr, const char* shown) {
        if (f.returnsValue()) { f.retSlot = f.slot(f.lname); f.declared[(size_t)f.retSlot] = 1; }
        Proc* savedProc = proc; int sf = forDepth, sd = doDepth;
        proc = &f; forDepth = doDepth = 0;
        parseBlock(f.body);
        proc = savedProc; forDepth = sf; doDepth = sd;
        if (!isKw("end")) err(1014, "Expected 'End'");
        adv(); expectKw(endWord, endErr, shown);
    }
    ClassInfo* cls = nullptr;                                    // the class being parsed
    ClassMember& member(const std::string& name) {
        std::string low = toLower(name);
        int i = cls->find(low);
        if (i < 0) {
            i = (int)cls->members.size();
            cls->index[low] = i;
            cls->members.emplace_back();
            cls->members.back().name = name;
        }
        return cls->members[(size_t)i];
    }
    void parseProc(bool priv, bool def) {
        if (proc) err(1002, "A procedure cannot be defined inside another procedure");
        bool isFunc = isKw("function"); adv();
        auto f = std::make_shared<Proc>();
        f->kind = isFunc ? Proc::Function : Proc::Sub;
        const size_t at = p;
        f->name = ident(); f->lname = toLower(f->name);
        f->isPrivate = priv; f->isDefault = def;
        claim(f->lname, 'p', at);
        if (inClass) {                                         // report these where they are, not at the end
            int i = cls->find(f->lname);
            if (i >= 0) { const ClassMember& m = cls->members[(size_t)i]; if (m.method || m.get || m.let || m.setp || m.field >= 0) errAt(at, 1041, "Name redefined"); }
            if (def && cls->defaultMember >= 0) errAt(at, 1052, "Cannot have multiple default property/method in a Class");
            if ((f->lname == "class_initialize" || f->lname == "class_terminate") && is(Tok::LParen) && peek().kind != Tok::RParen)
                err(1053, "Class initialize or terminate do not have arguments");
        }
        if (!is(Tok::LParen) && !atSep()) err(1005, "Expected '('");
        parseParams(*f);
        // The body may follow on the same line: Sub S(a) x = a End Sub
        parseBody(*f, isFunc ? "function" : "sub", isFunc ? 1015 : 1016, isFunc ? "Function" : "Sub");
        if (!inClass) { prog->procs.push_back(f); return; }
        ClassMember& m = member(f->name);
        m.k = ClassMember::Method; m.isPrivate = priv; m.method = f;
        if (def) setDefault(f->lname);
        if (f->lname == "class_initialize" || f->lname == "class_terminate") {
            (f->lname == "class_initialize" ? cls->initialize : cls->terminate) = f;
        }
    }
    void setDefault(const std::string& lname) {
        int i = cls->find(lname);
        if (cls->defaultMember >= 0 && cls->defaultMember != i) err(1052, "Cannot have multiple default property/method in a Class");
        cls->defaultMember = i;
    }
    void parseProperty(bool priv, bool def) {
        if (!inClass) { adv(); err(1048, "Must be defined inside a Class"); }
        if (proc) err(1002, "A procedure cannot be defined inside another procedure");
        adv();
        auto f = std::make_shared<Proc>();
        if (isKw("get")) f->kind = Proc::PropGet;
        else if (isKw("let")) f->kind = Proc::PropLet;
        else if (isKw("set")) f->kind = Proc::PropSet;
        else err(1049, "Expected Let or Set or Get in property declaration");
        adv();
        const size_t at = p;
        f->name = memberName(); f->lname = toLower(f->name);
        f->isPrivate = priv; f->isDefault = def;
        int seen = cls->find(f->lname);
        if (seen >= 0) {
            const ClassMember& m = cls->members[(size_t)seen];
            if (m.field >= 0 || (f->kind == Proc::PropGet ? m.get : f->kind == Proc::PropLet ? m.let : m.setp)) errAt(at, 1041, "Name redefined");
        }
        if (def && cls->defaultMember >= 0 && cls->defaultMember != seen) errAt(at, 1052, "Cannot have multiple default property/method in a Class");
        parseParams(*f);
        if (f->kind != Proc::PropGet && f->params.empty()) err(1054, "Property set or let must have at least one argument");
        parseBody(*f, "property", 1050, "Property");
        ClassMember& m = member(f->name);
        ProcP& where = f->kind == Proc::PropGet ? m.get : f->kind == Proc::PropLet ? m.let : m.setp;
        m.method.reset();                                      // a property takes the place of an earlier Sub or Function
        m.k = ClassMember::Property;
        where = f;
        if (def) setDefault(f->lname);
    }
    void parseClass() {
        if (proc || inClass) err(1002, "A Class cannot be defined inside a procedure or another Class");
        adv();
        auto ci = std::make_shared<ClassInfo>();
        const size_t at = p;
        ci->name = ident();
        claim(toLower(ci->name), 'k', at);
        ClassInfo* savedCls = cls; cls = ci.get(); inClass = true;
        while (true) {
            skipSeps();
            if (isKw("end") || is(Tok::End)) break;
            bool priv = isKw("private");
            Block tmp;
            if (isKw("option") || isKw("class") || !(isKw("public") || isKw("private") || isKw("dim") || isKw("sub") ||
                isKw("function") || isKw("property") || isKw("const") || isKw("default"))) err(1002, "A class holds only variables, constants and procedures");
            if (isKw("property") && !peekKw("get") && !peekKw("let") && !peekKw("set")) { adv(); err(1049, "Expected Let or Set or Get in property declaration"); }
            if (isKw("default") && !peekKw("property") && !peekKw("function") && !peekKw("sub")) err(1057, "'Default' specification must also specify 'Public'");
            parseStatement(tmp);
            if (!isKw("end")) endOfStatement();
            for (auto& s : tmp) {
                if (s->k == Stmt::DimS) for (auto& d : s->decls) {
                    ClassMember& m = member(d.var->name);
                    m.k = ClassMember::Field; m.isPrivate = priv; m.field = ci->nFields++; m.decl = d;
                } else if (s->k == Stmt::ConstS) for (auto& c : s->consts) {
                    ClassMember& m = member(c.first->name);
                    m.k = ClassMember::Constant; m.isPrivate = priv; m.value = c.second;
                }
            }
        }
        inClass = false; cls = savedCls;
        if (!isKw("end")) err(1014, "Expected 'End'");
        adv(); expectKw("class", 1047, "Class");
        prog->classes.push_back(ci);
    }

    // ---- assignment or call: a statement that starts with a name ----
    // What follows a "(" decides whose parentheses they are. In  Foo (a), b  and
    // Foo (a) & "x"  they belong to the first argument; in  arr(1) = 2,
    // obj.Item(1).Name = "x"  and  Foo(a)  they belong to the name.
    StmtP parseAssignOrCall() {
        const bool word = is(Tok::Ident) && !(isKw("goto") && peek().kind == Tok::Ident);
        if (!word && !is(Tok::Dot)) err(1024, "Expected statement");
        if (word && !canStartExpr()) err(1024, "Expected statement");
        auto s = mk(Stmt::CallS);
        ExprP lhs = parsePrimary();
        bool callForm = false;
        while (true) {
            if (is(Tok::Dot)) {
                if (cur().gap && p > 0) break;                   // Echo .Name : an argument
                adv(); lhs = mkMember(lhs, memberName());
            } else if (is(Tok::LParen)) {
                size_t save = p;
                std::vector<ExprP> args = parseArgs();
                if (is(Tok::Eq) || is(Tok::LParen) || (is(Tok::Dot) && !cur().gap)) { lhs = mkIndex(lhs, args); continue; }
                if (atSep() || atBlockEnd()) { s->callArgs = args; callForm = true; }
                else if (args.size() > 1) err(1044, "Cannot use parentheses when calling a Sub");
                else p = save;
                break;
            } else break;
        }
        if (!callForm && is(Tok::Eq)) {
            if (lhs->paren || (lhs->k != Expr::Var && lhs->k != Expr::Index && lhs->k != Expr::Member && lhs->k != Expr::Me)) err(1024, "Expected statement");
            adv();
            // Mid(var, start[, length]) = text : replace part of a string in place.
            if (lhs->k == Expr::Index && lhs->a->k == Expr::Var && lhs->a->lname == "mid" &&
                (lhs->args.size() == 2 || lhs->args.size() == 3)) {
                s->k = Stmt::MidS;
                s->target = lhs->args[0];
                s->callArgs.assign(lhs->args.begin() + 1, lhs->args.end());
            } else { s->k = Stmt::Assign; s->target = lhs; }
            s->value = parseExpr();
            return s;
        }
        s->callee = lhs;
        if (callForm) {
            if (s->callArgs.size() == 1) s->callArgs[0]->paren = true;      // Foo(x) passes x ByVal
            return s;
        }
        if (is(Tok::Comma) || canStartExpr()) {
            while (true) {
                if (is(Tok::Comma)) { s->callArgs.push_back(mkOmitted()); adv(); continue; }
                if (atSep() || atBlockEnd()) break;
                s->callArgs.push_back(parseExpr());
                if (!is(Tok::Comma)) break;
                adv();
            }
        } else if (lhs->k == Expr::Lit) err(1024, "Expected statement");
        else if (!atSep() && !atBlockEnd()) err(1002, "Syntax error");           // x And y
        return s;
    }

    // ---- expressions, loosest binding first ----
    ExprP parseExpr() {
        Deeper d(*this);
        ExprP l = parseEqv();
        while (isKw("imp")) { adv(); l = mkBinary(Op::Imp, l, parseEqv()); }
        return l;
    }
    ExprP parseEqv() { ExprP l = parseXor(); while (isKw("eqv")) { adv(); l = mkBinary(Op::Eqv, l, parseXor()); } return l; }
    ExprP parseXor() { ExprP l = parseOr();  while (isKw("xor")) { adv(); l = mkBinary(Op::Xor, l, parseOr());  } return l; }
    ExprP parseOr()  { ExprP l = parseAnd(); while (isKw("or"))  { adv(); l = mkBinary(Op::Or,  l, parseAnd()); } return l; }
    ExprP parseAnd() { ExprP l = parseNot(); while (isKw("and")) { adv(); l = mkBinary(Op::And, l, parseNot()); } return l; }
    ExprP parseNot() {
        if (!isKw("not")) return parseCmp();
        Deeper d(*this);
        adv(); return mkUnary(Op::Not, parseNot());
    }
    ExprP parseCmp() {
        ExprP l = parseConcat();
        while (true) {
            Op op;
            switch (cur().kind) {
                case Tok::Eq: op = Op::Eq; break;   case Tok::Ne: op = Op::Ne; break;
                case Tok::Lt: op = Op::Lt; break;   case Tok::Gt: op = Op::Gt; break;
                case Tok::Le: op = Op::Le; break;   case Tok::Ge: op = Op::Ge; break;
                default:
                    if (!isKw("is")) return l;
                    op = Op::Is;
            }
            adv();
            if (op == Op::Is && isKw("not")) { adv(); op = Op::IsNot; }       // a Is Not b
            l = mkBinary(op, l, parseConcat());
        }
    }
    ExprP parseConcat() { ExprP l = parseAdd(); int n = 0; while (is(Tok::Amp)) { adv(); chain(n); l = mkBinary(Op::Concat, l, parseAdd()); } return l; }
    void chain(int& n) { if (++n > 20000) err(16, "Expression too complex"); }
    ExprP parseAdd() {
        ExprP l = parseMod(); int n = 0;
        while (is(Tok::Plus) || is(Tok::Minus)) {
            Op op = is(Tok::Plus) ? Op::Add : Op::Sub; adv(); chain(n);
            l = mkBinary(op, l, parseMod());
        }
        return l;
    }
    ExprP parseMod()  { ExprP l = parseIDiv(); while (isKw("mod")) { adv(); l = mkBinary(Op::Mod, l, parseIDiv()); } return l; }
    ExprP parseIDiv() { ExprP l = parseMul();  while (is(Tok::Backslash)) { adv(); l = mkBinary(Op::IDiv, l, parseMul()); } return l; }
    ExprP parseMul() {
        ExprP l = parsePow();
        while (is(Tok::Star) || is(Tok::Slash)) {
            Op op = is(Tok::Star) ? Op::Mul : Op::Div; adv();
            l = mkBinary(op, l, parsePow());
        }
        return l;
    }
    ExprP parsePow() {                               // left to right: 2^3^2 is 64, and -3^2 is 9
        ExprP l = parseNeg();
        while (is(Tok::Caret)) { adv(); l = mkBinary(Op::Pow, l, parseNeg()); }
        return l;
    }
    ExprP parseNeg() {
        bool neg = false, any = false;
        while (is(Tok::Minus) || is(Tok::Plus)) { if (is(Tok::Minus)) neg = !neg; any = true; adv(); }
        ExprP e = parsePostfix();
        if (!any) return e;
        if (neg) {
            if (e->k == Expr::Lit && !e->paren && e->lit.type == Value::Type::Int && e->lit.i > 0) {
                e->lit = intLadder(-(long long)e->lit.i, e->lit.isub != Value::ISub::Long);
                e->op = Op::Neg;                             // no longer a literal to the comparison operators
                return e;
            }
            return mkUnary(Op::Neg, e);
        }
        e->paren = true;                             // +x is a value, not the variable itself
        return e;
    }
    ExprP parsePostfix() {
        ExprP e = parsePrimary();
        while (true) {
            if (is(Tok::Dot) && !(e->k == Expr::Lit && cur().gap)) { adv(); e = mkMember(e, memberName()); }
            else if (is(Tok::LParen)) e = mkIndex(e, parseArgs());
            else return e;
        }
    }
    ExprP parsePrimary() {
        switch (cur().kind) {
            case Tok::Number:  { Value v = cur().num; adv(); return mkLit(v); }
            case Tok::String:  { Value v = Value::str(cur().text); adv(); return mkLit(v); }
            case Tok::DateLit: {
                double ser; if (osParseDate(cur().text, true, ser) != 0) err(1002, "Invalid date literal '#" + cur().text + "#'");
                adv(); return mkLit(Value::date(ser));
            }
            case Tok::Dot:     { adv(); return mkMember(nullptr, memberName()); }      // .Name inside With
            case Tok::LParen:  {
                Deeper d(*this);
                adv(); ExprP e = parseExpr(); expect(Tok::RParen, 1006, "')'"); e->paren = true; return e;
            }
            case Tok::Ident: {
                if (!cur().bracketed && isReserved(cur().lower)) {
                    const std::string& w = cur().lower;
                    if (w == "true")    { adv(); return mkLit(Value::boolean(true)); }
                    if (w == "false")   { adv(); return mkLit(Value::boolean(false)); }
                    if (w == "nothing") { adv(); return mkLit(Value::nothing()); }
                    if (w == "empty")   { adv(); return mkLit(Value::empty()); }
                    if (w == "null")    { adv(); return mkLit(Value::null()); }
                    if (w == "me")      { adv(); return std::make_shared<Expr>(Expr::Me); }
                    if (w == "not")     { Deeper d(*this); adv(); return mkUnary(Op::Not, parseCmp()); }
                    if (w == "new")     {
                        adv();
                        auto e = std::make_shared<Expr>(Expr::New);
                        e->strict = env.strict;
                        e->name = ident(); e->lname = toLower(e->name);
                        e->sym = env.syms->of(e->lname, e->name);
                        return e;
                    }
                    err(1002, "Syntax error");
                }
                std::string nm = cur().text; adv(); return mkVar(nm);
            }
            default: err(1002, "Syntax error");
        }
    }
    std::vector<ExprP> parseArgs() {                 // ( a, , b )
        std::vector<ExprP> args;
        adv();                                       // the opening parenthesis
        if (is(Tok::RParen)) { adv(); return args; }
        while (true) {
            if (is(Tok::Comma))  { args.push_back(mkOmitted()); adv(); if (is(Tok::RParen)) { args.push_back(mkOmitted()); break; } continue; }
            args.push_back(parseExpr());
            if (!is(Tok::Comma)) break;
            adv();
            if (is(Tok::RParen)) { args.push_back(mkOmitted()); break; }
        }
        expect(Tok::RParen, 1006, "')'");
        return args;
    }
};

// ================================================================ OPERATORS
// Result types and errors follow OLE Automation's VarAdd, VarMul, ... which is
// what VBScript uses, with one more rung: Integer, Long, LongLong, Double.
namespace ops {
    using T = Value::Type;

    static double checked(double r) { if (!std::isfinite(r)) errOverflow(); return r; }
    static Value dbl(double r) { return Value::number(checked(r)); }
    static bool isByte(const Value& v) { return v.type == T::Int && v.isub == Value::ISub::Byte; }
    static Value ladder(long long r, const Value& a, const Value& b) {
        if (isByte(a) && isByte(b) && r >= 0 && r <= 255) return Value::byteVal((unsigned char)r);
        return intLadder(r, a.isNarrowInt() && b.isNarrowInt());
    }
    // The same for + - and *, where Empty takes the type of a Byte next to it.
    static Value sumLadder(long long r, const Value& a, const Value& b) {
        return a.isEmpty() && isByte(b) ? ladder(r, b, b) : b.isEmpty() && isByte(a) ? ladder(r, a, a) : ladder(r, a, b);
    }
    static bool addOvf(long long x, long long y, long long& r) {
        r = (long long)((unsigned long long)x + (unsigned long long)y);
        return (x >= 0) == (y >= 0) && (r >= 0) != (x >= 0);
    }
    static bool subOvf(long long x, long long y, long long& r) {
        r = (long long)((unsigned long long)x - (unsigned long long)y);
        return (x >= 0) != (y >= 0) && (r >= 0) != (x >= 0);
    }
    static bool mulOvf(long long x, long long y, long long& r) {
        r = (long long)((unsigned long long)x * (unsigned long long)y);
        if (x == 0 || y == 0) return false;
        if ((x == -1 && y == LLONG_MIN) || (y == -1 && x == LLONG_MIN)) return true;
        return r / y != x;
    }
    // The amount times 10000, for Currency arithmetic.
    static bool toScaled(const Value& v, long long& out) {
        if (v.type == T::Currency) { out = v.i64; return true; }
        if (v.isIntish()) { long long n = v.toI64(); return !mulOvf(n, 10000, out); }
        return toAmount(v.toDouble(), out);
    }
    static bool singleish(const Value& v) { return v.type == T::Double && v.single; }
    // Two operands of which at least one is a Single: does the result stay one?
    static bool keepsSingle(const Value& a, const Value& b) {
        return (singleish(a) && (singleish(b) || b.isNarrowInt())) || (singleish(b) && a.isNarrowInt());
    }
    static Value real(double r, const Value& a, const Value& b) {
        if (keepsSingle(a, b) && std::fabs(r) <= 3.4028234663852886e38) return Value::sng(r);
        return dbl(r);
    }
    static Value addsub(bool minus, const Value& a, const Value& b) {
        if (a.isNull() || b.isNull()) return Value::null();
        if (!minus) {
            if (a.isString() && b.isString()) { std::string r = a.s(); appendText(r, b.s()); return Value::str(std::move(r)); }
            if (a.isEmpty() && b.isString()) return b;
            if (b.isEmpty() && a.isString()) return a;
        }
        if (a.isIntish() && b.isIntish()) {
            long long x = a.toI64(), y = b.toI64(), r;
            if (!(minus ? subOvf(x, y, r) : addOvf(x, y, r))) return sumLadder(r, a, b);
            return Value::number(minus ? (double)x - (double)y : (double)x + (double)y);
        }
        double x = a.toDouble(), y = b.toDouble(), r = minus ? x - y : x + y;
        if (a.isDate() || b.isDate()) {
            if (minus && a.isDate() && b.isDate()) return Value::number(r);      // a number of days
            return r >= kMinDate && r < kMaxDate ? Value::date(r) : dbl(r);      // beyond the calendar: a number
        }
        if (a.type == T::Currency || b.type == T::Currency) {
            long long p, q, s;
            if (!toScaled(a, p) || !toScaled(b, q) || (minus ? subOvf(p, q, s) : addOvf(p, q, s))) errOverflow();
            return Value::currency(s);
        }
        return real(r, a, b);
    }
    static Value mul(const Value& a, const Value& b) {
        if (a.isNull() || b.isNull()) return Value::null();
        if (a.isIntish() && b.isIntish()) {
            long long x = a.toI64(), y = b.toI64(), r;
            if (!mulOvf(x, y, r)) return sumLadder(r, a, b);
            return dbl((double)x * (double)y);
        }
        const bool ca = a.type == T::Currency, cb = b.type == T::Currency;
        if ((ca || cb) && (ca || a.isIntish()) && (cb || b.isIntish())) {
            long long r;
            if (ca && cb ? !mulAmount(a.i64, b.i64, r) : mulOvf(ca ? a.i64 : b.i64, ca ? b.toI64() : a.toI64(), r)) errOverflow();
            return Value::currency(r);
        }
        return real(a.toDouble() * b.toDouble(), a, b);
    }
    static Value div(const Value& a, const Value& b) {
        if (a.isNull() || b.isNull()) return Value::null();
        double x = a.toDouble(), y = b.toDouble();
        if (y == 0) { if (x == 0) errOverflow(); raiseErr(11, "Division by zero"); }
        if (a.isEmpty() && b.isNarrowInt()) return Value::sng(x / y);
        return real(x / y, a, b);
    }
    // The operands of \ and Mod are rounded to whole numbers first.
    static Value intdiv(bool mod, const Value& a, const Value& b) {
        if (a.isNull() || b.isNull()) return Value::null();
        long long x = a.toI64(), y = b.toI64();
        if (y == 0) raiseErr(11, "Division by zero");
        if (y == -1) {                                   // the only quotient that can overflow
            if (mod) return ladder(0, a, b);
            if (x == LLONG_MIN) return Value::number(9223372036854775808.0);
            return ladder(-x, a, b);
        }
        return ladder(mod ? x % y : x / y, a, b);
    }
    static Value power(const Value& a, const Value& b) {
        if (a.isNull() || b.isNull()) return Value::null();
        double x = a.toDouble(), y = b.toDouble();
        if ((x == 0 && y < 0) || (x < 0 && std::floor(y) != y)) errBadCall();
        return dbl(osMath(MathFn::Pow, x, y));
    }
    static Value neg(const Value& v) {
        switch (v.type) {
            case T::Null:     return v;
            case T::Empty:    return Value::int16(0);
            case T::Bool:     return Value::int16(v.b ? 1 : 0);
            case T::Int:      return isByte(v) && v.i == 0 ? v : intLadder(-(long long)v.i, v.isub != Value::ISub::Long);
            case T::Int64:    return v.i64 == LLONG_MIN ? Value::number(9223372036854775808.0) : intLadder(-v.i64, false);
            case T::Currency: if (v.i64 == LLONG_MIN) errOverflow(); return Value::currency(-v.i64);
            case T::Date:     return -v.d >= kMinDate ? Value::date(-v.d) : Value::number(-v.d);
            case T::Double:   return v.single ? Value::sng(-v.d) : Value::number(-v.d);
            default:          return Value::number(-v.toDouble());
        }
    }
    // To the logical operators Empty is a Long zero, and a string is the number it
    // holds or else True or False.
    static bool logicOperand(const Value& v, Value& out) {
        double d;
        if (v.isEmpty()) { out = Value::integer(0); return true; }
        if (!v.isString()) return false;
        if (parseNumber(v.s(), d) != 0) { out = Value::boolean(v.toBool()); return true; }
        long long n = v.toI64();
        out = n >= INT32_MIN && n <= INT32_MAX ? Value::integer((int32_t)n) : Value::big(n);
        return true;
    }
    static Value lnot(const Value& v) {
        Value t;
        if (v.isNull()) return v;
        if (logicOperand(v, t)) return lnot(t);
        if (v.type == T::Bool) return Value::boolean(!v.b);
        if (isByte(v)) return Value::byteVal((unsigned char)~v.i);
        long long r = ~v.toI64();
        return v.type == T::Int64 ? Value::big(r) : intLadder(r, v.isNarrowInt());
    }
    static Value logic(Op op, const Value& a, const Value& b) {
        Value ta, tb;
        const bool xa = logicOperand(a, ta), xb = logicOperand(b, tb);
        if (xa || xb) return logic(op, xa ? ta : a, xb ? tb : b);
        if (a.isNull() || b.isNull()) {
            // Null means "unknown": the answer is known only when the other side decides it.
            if (a.isNull() && b.isNull()) return Value::null();
            const Value& k = a.isNull() ? b : a;
            long long n = k.type == T::Bool ? (k.b ? -1 : 0) : k.toI64();
            if (op == Op::And && n == 0) return lnot(lnot(k));
            if (op == Op::Or && n != 0)  return lnot(lnot(k));
            if (op == Op::Imp && b.isNull() && n != -1) return lnot(k);            // x Imp Null is Not x, unless that is 0
            if (op == Op::Imp && a.isNull() && n != 0)  return lnot(lnot(k));
            return Value::null();
        }
        if (a.type == T::Bool && b.type == T::Bool) {
            bool x = a.b, y = b.b;
            return Value::boolean(op == Op::And ? (x && y) : op == Op::Or ? (x || y) : op == Op::Xor ? (x != y)
                                : op == Op::Eqv ? (x == y) : (!x || y));
        }
        long long x = a.toI64(), y = b.toI64(), r;
        switch (op) {
            case Op::And: r = x & y; break;
            case Op::Or:  r = x | y; break;
            case Op::Xor: r = x ^ y; break;
            case Op::Eqv: r = ~(x ^ y); break;
            default:      r = ~x | y; break;
        }
        if (isByte(a) && isByte(b)) return Value::byteVal((unsigned char)r);
        return intLadder(r, a.isNarrowInt() && b.isNarrowInt());
    }
    static int sign(double x, double y) { return x < y ? -1 : (x > y ? 1 : 0); }
    static int sign(const std::string& x, const std::string& y) { int c = x.compare(y); return c < 0 ? -1 : (c > 0 ? 1 : 0); }
    // Compare two non-Null values. Between a string and a number or Boolean it
    // matters, as in VBScript, which of the two is a literal in the source:
    //   a literal number    the number in the string counts; if there is none, see NoNumber
    //   a literal string    the number is converted to a string
    //   neither             the string is always the greater one
    // NoNumber (or minus that) means: not equal, and which is the greater one cannot be said.
    // VBScript has an error 13 for both questions, but "abc" = 5 has a perfectly good answer.
    enum { LeftLit = 1, RightLit = 2, NoNumber = 2 };
    static int compare(const Value& a, const Value& b, int lits) {
        if (a.type == T::Int && b.type == T::Int) return a.i < b.i ? -1 : (a.i > b.i ? 1 : 0);
        if (a.isArray() || b.isArray() || a.isMissing() || b.isMissing()) errMismatch();
        const bool as = a.isString(), bs = b.isString();
        if (as && bs) return sign(a.s(), b.s());
        if (as || bs) {
            const Value& sv = as ? a : b; const Value& nv = as ? b : a;
            int c = 1; double x;
            if (nv.isEmpty()) c = sv.s().empty() ? 0 : 1;
            else if ((lits & (as ? RightLit : LeftLit)) && nv.type != T::Bool) c = parseNumber(sv.s(), x) ? NoNumber : sign(x, nv.toDouble());
            else if (lits & (as ? LeftLit : RightLit)) c = sign(sv.s(), nv.toStr());
            return as ? c : -c;
        }
        if (a.isIntish() && b.isIntish()) { long long x = a.toI64(), y = b.toI64(); return x < y ? -1 : (x > y ? 1 : 0); }
        if (a.type == T::Currency && b.type == T::Currency) return a.i64 < b.i64 ? -1 : (a.i64 > b.i64 ? 1 : 0);
        if (singleish(a) || singleish(b)) return sign((double)(float)a.toDouble(), (double)(float)b.toDouble());      // CSng(0.1) = 0.1
        return sign(a.toDouble(), b.toDouble());
    }
    // The easy-going comparison List uses: text that holds a number equals it.
    static int compareLoose(const Value& a, const Value& b) {
        double x;
        if (a.isString() != b.isString() && parseNumber((a.isString() ? a : b).s(), x) != 0) return compare(a, b, 0);
        return compare(a, b, LeftLit | RightLit);
    }
    static bool decide(Op op, int c) {
        switch (op) {
            case Op::Eq: return c == 0;  case Op::Ne: return c != 0;
            case Op::Lt: return c < 0;   case Op::Gt: return c > 0;
            case Op::Le: return c <= 0;  default:     return c >= 0;
        }
    }
}

// The texts of VBScript's run-time errors, for Err.Raise without a description.
static std::string standardError(long n) {
    static const std::map<long, const char*> m = {
        {5,"Invalid procedure call or argument"},{6,"Overflow"},{7,"Out of memory"},{9,"Subscript out of range"},
        {10,"This array is fixed or temporarily locked"},{11,"Division by zero"},{13,"Type mismatch"},{14,"Out of string space"},
        {17,"Can't perform requested operation"},{28,"Out of stack space"},{35,"Sub or Function not defined"},
        {48,"Error in loading DLL"},{51,"Internal error"},{52,"Bad file name or number"},{53,"File not found"},
        {54,"Bad file mode"},{55,"File already open"},{57,"Device I/O error"},{58,"File already exists"},{61,"Disk full"},
        {62,"Input past end of file"},{67,"Too many files"},{68,"Device unavailable"},{70,"Permission denied"},
        {71,"Disk not ready"},{74,"Can't rename with different drive"},{75,"Path/File access error"},{76,"Path not found"},
        {91,"Object variable not set"},{92,"For loop not initialized"},{94,"Invalid use of Null"},
        {322,"Can't create necessary temporary file"},{424,"Object required"},{429,"ActiveX component can't create object"},
        {430,"Class doesn't support Automation"},{432,"File name or class name not found during Automation operation"},
        {438,"Object doesn't support this property or method"},{440,"Automation error"},{445,"Object doesn't support this action"},
        {446,"Object doesn't support named arguments"},{447,"Object doesn't support current locale setting"},
        {448,"Named argument not found"},{449,"Argument not optional"},{450,"Wrong number of arguments or invalid property assignment"},
        {451,"Object not a collection"},{453,"Specified DLL function not found"},{457,"This key is already associated with an element of this collection"},
        {458,"Variable uses an Automation type not supported in Amber"},{462,"The remote server machine does not exist or is unavailable"},
        {481,"Invalid picture"},{500,"Variable is undefined"},{501,"Illegal assignment"},{502,"Object not safe for scripting"},
        {503,"Object not safe for initializing"},{504,"Object not safe for creating"},{505,"Invalid or unqualified reference"},
        {506,"Class not defined"},{507,"An exception occurred"},{5016,"Regular Expression object expected"},
        {5017,"Syntax error in regular expression"},{5018,"Unexpected quantifier"},{5019,"Expected ']' in regular expression"},
        {5020,"Expected ')' in regular expression"},{5021,"Invalid range in character set"},{32811,"Element not found"}};
    auto it = m.find(n);
    return it == m.end() ? "Unknown runtime error" : it->second;
}

// VBScript's number for an error code (HRESULT) from Windows or COM, or the
// code itself when it knows none.
static long errorNumber(long code) {
    static const std::map<uint32_t, long> m = {
        {0x80004001,445},{0x80004002,430},{0x80020001,438},{0x80020003,438},{0x80020004,448},{0x80020005,13},{0x80020006,438},{0x80020007,446},
        {0x80020008,458},{0x8002000A,6},{0x8002000B,9},{0x8002000C,447},{0x8002000D,10},{0x8002000E,450},{0x8002000F,449},{0x80020011,451},
        {0x80020012,11},{0x8002802F,453},{0x80028CA0,13},{0x80028CA1,9},{0x80028CA2,57},{0x80028CA3,322},{0x80029C4A,48},
        {0x80030002,432},{0x80030003,76},{0x80030004,67},{0x80030005,70},{0x80030008,7},{0x80030012,67},{0x80030013,70},{0x8003001D,57},{0x8003001E,57},
        {0x80030020,75},{0x80030021,70},{0x80030050,58},{0x80030070,61},{0x800300FC,53},{0x80030100,70},{0x80030101,70},{0x80030103,57},
        {0x80040154,429},{0x800401E3,429},{0x800401E6,432},{0x800401EA,432},{0x800401F3,429},{0x800401F5,429},{0x800401FE,429},
        {0x80070005,70},{0x8007000E,7},{0x80070057,5},{0x800706BA,462},{0x80080005,429}};
    uint32_t u = (uint32_t)code;
    if ((u & 0x9FFF0000u) == 0x800A0000u) return (long)(u & 0xFFFFu);      // 0x800Axxxx is error xxxx
    auto it = m.find(u);
    return it == m.end() ? code : it->second;
}

// ---- Err ----
struct ErrObject : IObject {
    long number = 0, helpContext = 0;
    std::string source, description, helpFile;
    std::string typeName() const override { return "Object"; }
    void clear() { number = 0; helpContext = 0; source.clear(); description.clear(); helpFile.clear(); }
    Value get(Interpreter&, const std::string& name, Args& args) override {
        std::string n = toLower(name);
        if (n.empty() || n == "number") return Value::integer((int32_t)number);
        if (n == "description") return Value::str(description);
        if (n == "source")      return Value::str(source);
        if (n == "helpfile")    return Value::str(helpFile);
        if (n == "helpcontext") return Value::integer((int32_t)helpContext);
        if (n == "clear")       { clear(); return Value::empty(); }
        if (n == "raise") {
            if (!args.has(0)) errArgCount(name);
            long num = args[0].toLong();
            if (num == 0) errBadCall();
            num = errorNumber(num);
            // What is left out keeps the value it has in Err, if any.
            if (args.has(1)) source = args[1].toStr();
            if (args.has(2)) description = args[2].toStr();
            if (args.has(3)) helpFile = args[3].toStr();
            if (args.has(4)) helpContext = args[4].toLong();
            AmberError e(num, description.empty() ? standardError(num) : description, source.empty() ? "Amber runtime error" : source);
            e.raised = true;
            throw e;
        }
        errMember(name);
    }
    void set(Interpreter&, const std::string& name, Args&, const Value& v, bool isSet) override {
        std::string n = toLower(name);
        if (isSet) errMember(name);
        if (n.empty() || n == "number") number = v.toLong();
        else if (n == "description") description = v.toStr();
        else if (n == "source")      source = v.toStr();
        else if (n == "helpfile")    helpFile = v.toStr();
        else if (n == "helpcontext") helpContext = v.toLong();
        else errMember(name);
    }
    bool tryDefault(Interpreter&, Value& out) override { out = Value::integer((int32_t)number); return true; }
};

// ---- an instance of a script-defined class ----
struct ClassInstance : IObject {
    std::shared_ptr<ClassInfo> cls;
    std::vector<Value> fields;
    unsigned long long serial = 0;   // its place in Interpreter::endings; 0: no Class_Terminate, or it has run
    std::string typeName() const override { return cls->name; }
    bool byRefArgs() const override { return true; }
    bool takesObjects() const override { return true; }              // Property Let gets it as it is
    bool saysGoodbye() const override { return serial != 0; }
    Value get(Interpreter& in, const std::string& name, Args& args) override;
    void set(Interpreter& in, const std::string& name, Args& args, const Value& val, bool isSet) override;
    Value* slot(Interpreter& in, const std::string& lname, Args& args) override;
    bool tryDefault(Interpreter& in, Value& out) override;
};

// A built-in function. Unless `raw`, object arguments are replaced by their
// default values before the call, as VBScript does.
struct Builtin {
    const char* name;
    int minArgs, maxArgs;            // -1: any number
    bool raw;
    Value (*fn)(Interpreter&, Args&);
    bool refs = false;               // changes the variables it is given (Erase)
};

struct AmberObject;                  // the host object, defined with the other natives
class Interpreter;
static void showError(const AmberError& e, Interpreter& in);

// ============================================================== INTERPRETER
class Interpreter {
public:
    struct Slot {
        Value  v;
        Value* ref = nullptr;        // a ByRef parameter: the caller's variable
        bool   live = false, isConst = false;
        Value& at() { return ref ? *ref : v; }
    };
    struct Frame {
        Proc* proc = nullptr;        // null: script level
        std::vector<Slot> slots;
        std::unordered_map<std::string, Slot> extras;   // locals created by Execute
        std::shared_ptr<LocalProcs> locals;             // procedures created by Execute: they are local as well
        bool ownLocals = false;                         // made here, not seen because this is one of them
        ClassInstance* self = nullptr;
        ObjectPtr pin;               // keeps self alive while its method runs
        bool resumeNext = false;
        std::vector<Value> with;
    };

    Interpreter();
    ~Interpreter() { shutDown(); }
    Interpreter(const Interpreter&) = delete;
    Interpreter& operator=(const Interpreter&) = delete;

    // ---------------------------------------------------------- running code
    // Parse and run a whole script.
    void run(const std::string& source, const std::string& baseDir, const std::string& fullPath) {
        if (!fullPath.empty()) included.insert(includeKey(fullPath));
        files[0] = fullPath;
        auto prog = parse(source, baseDir, 0, false, true);
        hoist(*prog);
        execTop(prog->body);
    }
    // Only check the syntax (used before building an executable).
    void checkSyntax(const std::string& source, const std::string& baseDir) { parse(source, baseDir, 0, false, true); }

    // Execute / ExecuteGlobal.
    void executeString(const std::string& src, bool global) {
        bool local = !global && cur->proc;
        auto prog = parse(src, scriptDir, 1, local, false);
        if (global && cur->proc) { FramePush g(*this); hoist(*prog); execTop(prog->body); return; }      // at script level
        hoist(*prog, local);
        ErrModeScope m(*this);
        execTop(prog->body);
    }
    Value evalString(const std::string& src) {
        bool local = cur->proc != nullptr;
        std::string key = (local ? "l" : "g") + src;
        auto it = evalCache.find(key);
        if (it == evalCache.end()) {
            Lexer lx(src, 1);
            Parser q(lx.tokenize(), makeEnv(scriptDir, 1, local, false));
            ExprP e = q.parseSingleExpr();
            if (evalCache.size() > 500) evalCache.clear();
            it = evalCache.emplace(key, e).first;
        }
        ExprP e = it->second;                         // keep it alive through the call
        ErrModeScope m(*this);
        const size_t mark = anchors.size();
        Value v = eval(e.get());
        letGo(mark);
        return v;
    }

    // ---------------------------------------------------------- services for the native objects
    Value callProc(Proc* f, Args& a, ClassInstance* self);
    Value callBuiltin(const Builtin& b, Args& a);
    // What the default member of an object gives, which may be another object.
    Value defaultOf(const Value& v) {
        if (!v.ref) raiseErr(91, "Object variable not set");
        ObjectPtr hold = v.objPtr();
        Value out;
        if (!hold->tryDefault(*this, out)) errMember("");
        return out;
    }
    // The value of an object in a calculation: what its default member gives, or the
    // default member of that. (VBScript asks once, and has an error 13 for an object.)
    Value valueOf(const Value& v) {
        Value out = v;
        for (int k = 0; out.isObject(); ++k) {
            if (k == 20) errMismatch();                              // it goes round in circles
            Value next = defaultOf(out); out = std::move(next);
        }
        return out;
    }
    // What x = v stores without Set: the value of an object, or the object itself when it
    // has none of its own. (VBScript insists on Set there: error 438 or 450.) Nothing stays
    // error 91: a script looks at that after x = sheet.Cells.Find("abc").
    Value letValue(const Value& v) {
        if (!v.isObject()) return v;
        try { return defaultOf(v); }
        catch (AmberError& e) {
            const bool none = e.number == 438 || e.number == 450;
            if (e.line || !none) throw;                              // something went wrong in the default member
            return v;
        }
    }
    std::string textOf(const Value& v) { return v.isObject() ? valueOf(v).toStr() : v.toStr(); }
    // v(args): an array element, or an object's default member.
    Value indexValue(const Value& v, Args& a, const std::string& name) {
        if (v.isArray()) {
            if (a.empty()) return v;
            return v.arr()->data[arrayPos(*v.arr(), a)];
        }
        if (v.isObject()) {
            if (!v.ref) raiseErr(91, "Object variable not set");
            anchor(v);
            ObjectPtr hold = v.objPtr();
            return hold->get(*this, std::string(), a);
        }
        if (a.empty() && !v.isEmpty()) return v;
        raiseErr(13, "Type mismatch" + (name.empty() ? std::string() : ": '" + name + "'"));
    }
    // An object as an index: its value when that is a plain one.
    long long indexOf(const Value& v) {
        if (!v.isObject()) return v.toI64();
        Value d;
        try { d = valueOf(v); } catch (AmberError&) { errMismatch(); }
        return d.toI64();
    }
    size_t arrayPos(const ArrayData& ad, const Args& a) {
        int idx[60]; size_t n = a.size();
        if (n > 60) raiseErr(9, "Subscript out of range");
        for (size_t k = 0; k < n; ++k) {
            long long i = a[k].type == Value::Type::Int ? a[k].i : indexOf(a[k]);
            if (i < INT32_MIN || i > INT32_MAX) raiseErr(9, "Subscript out of range");
            idx[k] = (int)i;
        }
        return ad.flatIndex(idx, n);
    }
    Value newInstance(const std::shared_ptr<ClassInfo>& ci);
    Value makeFuncRef(const std::string& name);
    Value createNative(const std::string& lname);      // New Dictionary, ...; Missing when unknown
    Sym*  symbol(const std::string& name) { return syms.of(toLower(name), name); }

    std::shared_ptr<ErrObject>   errObj;
    std::shared_ptr<AmberObject> host;
    std::string scriptDir;
    std::vector<std::string> files{"", ""};            // source files: 0 the script, 1 Execute and Eval
    bool quitPending = false; int quitCode = 0;        // Amber.Quit inside a destructor
    bool quitting = false;                             // on the way out: the locals of what was running just go
    [[noreturn]] void quit(int code) { quitting = true; throw QuitSignal{code}; }
    double deadline = 0; unsigned tick = 0;            // Amber.Timeout
    void checkDeadline();
    void waited() { if (deadline > 0) checkDeadline(); }                 // after something that took a while
    // The object a.b.c goes through on its way to c stays until the statement is done:
    // that is when its Class_Terminate runs, and some COM objects do not survive less.
    // The same goes for an object that is new, or the result of a call.
    std::vector<Value> anchors;
    Value kept(Value v) { if (v.isObject() && v.ref && v.obj()->saysGoodbye()) anchors.push_back(v); return v; }
    void anchor(const Value& v) {
        if (v.isObject() && v.ref && (v.obj()->isComRef() || (v.ref.use_count() == 1 && v.obj()->saysGoodbye()))) anchors.push_back(v);
    }
    void letGo(size_t mark) { while (anchors.size() > mark) { Value dead = std::move(anchors.back()); anchors.pop_back(); } }
    // On Error Resume Next is in force in one of the callers, so an error is not the end.
    bool callerResumes = false;
    // While Amber itself asks for a value and does without when there is none.
    struct Asking {
        Interpreter& in; bool saved;
        explicit Asking(Interpreter& i) : in(i), saved(i.callerResumes) { in.callerResumes = true; }
        ~Asking() { in.callerResumes = saved; }
        Asking(const Asking&) = delete;
        Asking& operator=(const Asking&) = delete;
    };
    ClassInstance* currentSelf() const { return cur->self; }
    void shutDown();
    void runTerminator(ClassInstance* ci);

    // A reusable argument list, so that a call does not allocate one each time.
    struct ArgList {
        Interpreter& in; Args* a;
        explicit ArgList(Interpreter& i) : in(i) {
            if (in.argPool.empty()) a = new Args(); else { a = in.argPool.back(); in.argPool.pop_back(); }
        }
        ~ArgList() { a->reset(); in.argPool.push_back(a); }
        ArgList(const ArgList&) = delete;
        ArgList& operator=(const ArgList&) = delete;
        Args& operator*() const { return *a; }
        Args* operator->() const { return a; }
    };

private:
    SymTab syms;
    std::set<std::string> included;
    std::unordered_map<std::string, ExprP> evalCache;
    std::vector<std::shared_ptr<ClassInfo>> allClasses;
    // Living objects that have a Class_Terminate, oldest first.
    std::map<unsigned long long, std::weak_ptr<ClassInstance>> endings;
    std::vector<Value> unborn;                         // objects whose Class_Initialize called Amber.Quit
    unsigned long long lastSerial = 0;
    void sayGoodbye(ClassInstance* ci);
    std::vector<std::unique_ptr<Frame>> frames;        // frames[0] is the script level
    size_t depth = 0;
    Frame* cur = nullptr;
    std::vector<Args*> argPool;
    bool down = false;

    void setupConstants();
    void registerBuiltins();

    // ---------------------------------------------------------- frames
    struct FramePush {
        Interpreter& in; Frame* f; bool saved;
        explicit FramePush(Interpreter& i) : in(i), saved(i.callerResumes) {
            in.callerResumes = saved || in.cur->resumeNext;
            if (in.depth + 1 >= in.frames.size()) in.frames.emplace_back(new Frame());
            f = in.frames[++in.depth].get();
            in.cur = f;
        }
        ~FramePush() {
            // Take the locals off the stack before destroying them, the last one first:
            // that can run a Class_Terminate, which needs frames of its own.
            std::vector<Slot> dead; dead.swap(f->slots);
            std::unordered_map<std::string, Slot> dead2; if (!f->extras.empty()) dead2.swap(f->extras);
            std::vector<Value> dead3; if (!f->with.empty()) dead3.swap(f->with);
            ObjectPtr pin = std::move(f->pin);
            f->proc = nullptr; f->self = nullptr; f->resumeNext = false; f->pin.reset(); f->locals.reset(); f->ownLocals = false;
            --in.depth; in.cur = in.frames[in.depth].get();
            in.callerResumes = saved;
            while (!dead.empty()) dead.pop_back();
            if (f->slots.capacity() == 0) f->slots.swap(dead);   // keep the allocation
        }
        FramePush(const FramePush&) = delete;
        FramePush& operator=(const FramePush&) = delete;
    };
    struct ErrModeScope {                              // Execute and Eval handle errors on their own
        Interpreter& in; Frame* f; bool saved, outer;
        explicit ErrModeScope(Interpreter& i) : in(i), f(i.cur), saved(f->resumeNext), outer(i.callerResumes) { in.callerResumes = outer || saved; f->resumeNext = false; }
        ~ErrModeScope() { f->resumeNext = saved; in.callerResumes = outer; }
        ErrModeScope(const ErrModeScope&) = delete;
        ErrModeScope& operator=(const ErrModeScope&) = delete;
    };

    // ---------------------------------------------------------- setting up
    Parser::Env makeEnv(const std::string& dir, int file, bool dynamic, bool allowInclude) {
        Parser::Env env;
        env.syms = &syms; env.files = &files; env.included = &included;
        env.baseDir = dir; env.file = file; env.dynamic = dynamic; env.allowInclude = allowInclude;
        return env;
    }
    std::shared_ptr<Program> parse(const std::string& src, const std::string& dir, int file, bool dynamic, bool inc) {
        auto prog = std::make_shared<Program>();
        Lexer lx(src, file);
        Parser q(lx.tokenize(), makeEnv(dir, file, dynamic, inc));
        q.parseProgram(*prog);
        return prog;
    }
    // Procedures, classes, Dim'd names and constants exist before the first
    // statement runs, wherever they are written.
    void hoist(Program& prog, bool local = false) {
        if (local && !prog.procs.empty()) {
            if (!cur->ownLocals) { cur->locals = std::make_shared<LocalProcs>(cur->locals ? *cur->locals : LocalProcs()); cur->ownLocals = true; }
            for (auto& f : prog.procs) { (*cur->locals)[f->lname] = f; f->home = cur->locals; }
        } else for (auto& f : prog.procs) syms.of(f->lname, f->name)->proc = f;
        for (auto& c : prog.classes) { allClasses.push_back(c); syms.of(toLower(c->name), c->name)->cls = c; }
        if (local) return;
        for (auto& e : prog.dims) syms.makeLive(e->sym);
        for (auto& c : prog.consts) {
            if (c.first->sym->live || !isConstant(c.second.get())) continue;
            try { setConst(c.first.get(), eval(c.second.get())); c.first->defined = true; } catch (AmberError&) { }   // reported when it runs
        }
    }
    static bool isConstant(const Expr* e) {
        switch (e->k) {
            case Expr::Lit:    return true;
            case Expr::Unary:  return isConstant(e->a.get());
            case Expr::Binary: return isConstant(e->a.get()) && isConstant(e->b.get());
            case Expr::Var:    return e->sym->isConst || (e->sym->hasConst && !e->sym->live);
            default:           return false;
        }
    }

    // ---------------------------------------------------------- names
    static int memberOf(const Expr* e, const ClassInfo* ci) {
        Expr* m = const_cast<Expr*>(e);                // the cache is not part of its meaning
        if (m->clsSeen != ci) { m->clsSeen = ci; m->member = ci->find(e->lname); }
        return m->member;
    }
    Slot* localSlot(const Expr* e) {
        Frame& f = *cur;
        if (e->slot >= 0) return &f.slots[(size_t)e->slot];
        if (!e->dyn || !f.proc) return nullptr;
        auto it = f.proc->slotOf.find(e->lname);
        if (it != f.proc->slotOf.end()) return &f.slots[(size_t)it->second];
        auto x = f.extras.find(e->lname);
        return x == f.extras.end() ? nullptr : &x->second;
    }
    // The variable a name stands for, or null when it is not an existing variable.
    Value* findVar(const Expr* e, bool* isConst = nullptr) {
        Slot* s = localSlot(e);
        if (s && s->live) { if (isConst) *isConst = s->isConst; return &s->at(); }
        if (ClassInstance* self = cur->self) {
            int m = memberOf(e, self->cls.get());
            if (m >= 0) {
                const ClassMember& cm = self->cls->members[(size_t)m];
                return cm.k == ClassMember::Field ? &self->fields[(size_t)cm.field] : nullptr;
            }
        }
        if (e->sym->live) { if (isConst) *isConst = e->sym->isConst; return &e->sym->v; }
        return nullptr;
    }
    // Is this name something other than a variable: a procedure, a function, ...?
    // The procedure of that name, as seen from here.
    ProcP procOf(const std::string& lname, const Sym* y) const {
        if (cur->locals) { auto it = cur->locals->find(lname); if (it != cur->locals->end()) return it->second; }
        return y->proc;
    }
    bool isCallable(const Expr* e) {
        if (cur->self && memberOf(e, cur->self->cls.get()) >= 0) return true;
        return e->sym->proc || e->sym->hasConst || e->sym->bi || (cur->locals && cur->locals->count(e->lname));
    }
    // Create the variable: local inside a procedure, global at script level. The text that
    // Execute runs in a procedure has locals of its own only where it says Dim.
    Value* createVar(const Expr* e) {
        if (cur->proc && e->slot >= 0) {
            Slot& s = cur->slots[(size_t)e->slot];
            s.live = true;
            return &s.at();
        }
        syms.makeLive(e->sym);
        return &e->sym->v;
    }
    Value* undeclared(const Expr* e) {
        if (e->strict) raiseErr(500, "Variable is undefined: '" + e->name + "'");
        return createVar(e);
    }
    void setConst(const Expr* e, const Value& v) {
        if (cur->proc && e->slot >= 0) {
            Slot& s = cur->slots[(size_t)e->slot];
            s.live = s.isConst = true; storeValue(s.v, v);
        } else { syms.makeLive(e->sym); storeValue(e->sym->v, v); e->sym->isConst = true; }
    }
    // Inside Function F, the name F is its result, but F(...) calls it again.
    bool isOwnName(const Expr* e) const { return cur->proc && e->slot >= 0 && e->slot == cur->proc->retSlot; }

    // Call what a name stands for. The name is known not to be a variable.
    Value callNamed(const Expr* e, Args& a, bool brackets = false) {
        if (ClassInstance* self = cur->self) {
            int m = memberOf(e, self->cls.get());
            if (m >= 0) return memberGet(self, m, e->name, a);
        }
        Sym* y = e->sym;
        if (y->proc || cur->locals) if (ProcP hold = procOf(e->lname, y)) return callProc(hold.get(), a, nullptr);
        if (y->bi && !y->hasConst) return callBuiltin(*y->bi, a);
        if (y->hasConst && a.empty()) return y->bconst;
        if (e->strict && !y->hasConst) raiseErr(500, "Variable is undefined: '" + e->name + "'");
        if (brackets || !a.empty() || y->hasConst) raiseErr(13, "Type mismatch: '" + e->name + "'");
        return Value::empty();
    }
public:
    Value memberGet(ClassInstance* self, int m, const std::string& name, Args& a);
    void  memberSet(ClassInstance* self, int m, const std::string& name, Args& a, const Value& v, bool isSet);
private:

    // ---------------------------------------------------------- expressions
    // A value for use in a calculation: objects are replaced by their default member.
    Value evalV(const Expr* e) {
        Value v = eval(e);
        return v.isObject() ? valueOf(v) : v;
    }
    Value eval(const Expr* e) {
        if (e->k > Expr::Me) stackCheck();
        switch (e->k) {
            case Expr::Lit: return e->lit;
            case Expr::Var: {
                if (Value* v = findVar(e)) return *v;
                ArgList none(*this);
                return callNamed(e, *none);
            }
            case Expr::Me:
                if (!cur->self) errMember("Me");
                return Value::object(cur->self->shared_from_this());
            case Expr::Unary: {
                Value v = evalV(e->a.get());
                return e->op == Op::Neg ? ops::neg(v) : ops::lnot(v);
            }
            case Expr::Binary: return evalBinary(e);
            case Expr::Member: {
                Value tgt = target(e);
                ArgList none(*this);
                return tgt.obj()->get(*this, e->name, *none);
            }
            case Expr::Index:   return evalIndex(e);
            case Expr::New:     return evalNew(e);
            case Expr::Omitted: return Value::missing();
        }
        return Value::empty();
    }
    // The object left of a dot.
    Value target(const Expr* e) {
        Value tgt;
        if (e->a) tgt = eval(e->a.get());
        else {
            if (cur->with.empty()) raiseErr(505, "Invalid or unqualified reference");
            tgt = cur->with.back();
        }
        if (tgt.isObject() && tgt.ref) { anchor(tgt); return tgt; }
        raiseErr(424, "Object required" + quoted(e->a.get()));
    }
    static std::string quoted(const Expr* e) {
        if (!e || (e->k != Expr::Var && e->k != Expr::Member)) return "";
        return ": '" + e->name + "'";
    }
    Value evalNew(const Expr* e) {
        // A class of your own goes before a native object, except that VBScript
        // itself has a RegExp, which cannot be replaced.
        if (e->sym->cls && e->lname != "regexp") return kept(newInstance(e->sym->cls));
        Value v = createNative(e->lname);
        if (v.isMissing() && e->strict && !e->sym->live && !e->sym->proc) raiseErr(500, "Variable is undefined: '" + e->name + "'");
        if (v.isMissing()) raiseErr(506, "Class not defined: '" + e->name + "'");
        return v;
    }
    // A literal or an existing variable that is not an object: usable in place,
    // without a copy. Null for everything else.
    const Value* simple(const Expr* e) {
        if (e->k == Expr::Lit) return e->lit.isObject() ? nullptr : &e->lit;
        if (e->k != Expr::Var) return nullptr;
        const Value* v = findVar(e);
        return v && !v->isObject() ? v : nullptr;
    }
    // Do the arguments of a call to this name need to be passed ByRef?
    bool takesRefs(const Expr* t, bool statement = false) {
        return t->sym->proc || (cur->self && memberOf(t, cur->self->cls.get()) >= 0) || (statement && t->sym->bi && t->sym->bi->refs) ||
               (cur->locals && cur->locals->count(t->lname));
    }
    Value evalIndex(const Expr* e) {
        const Expr* t = e->a.get();
        ArgList a(*this);
        if (t->k == Expr::Var) {
            if (!isOwnName(t)) {
                if (Value* v = findVar(t)) {
                    if (v->isArray() && !e->args.empty()) {
                        if (e->args.size() == 1 && v->arr()->uppers.size() == 1) {
                            const Value* ix = simple(e->args[0].get());
                            if (ix && ix->type == Value::Type::Int) {
                                const ArrayData& ad = *v->arr(); const int first = ad.lower(0);
                                if (ix->i < first || ix->i > ad.uppers[0]) raiseErr(9, "Subscript out of range: '" + t->name + "'");
                                return ad.data[(size_t)(ix->i - first)];
                            }
                        }
                        ArrayPtr hold = v->arrPtr();           // the index may run code that replaces it
                        evalArgs(e->args, *a, false);
                        return hold->data[arrayPos(*hold, *a)];
                    }
                    Value hold = *v;
                    evalArgs(e->args, *a, hold.isObject() && hold.ref && hold.obj()->byRefArgs());
                    return indexValue(hold, *a, t->name);
                }
            } else if (cur->self) {                             // recursion in a method
                evalArgs(e->args, *a, true, true);
                return callProc(cur->proc, *a, cur->self);
            }
            const bool refs = takesRefs(t);
            evalArgs(e->args, *a, refs, refs);
            return callNamed(t, *a, true);
        }
        if (t->k == Expr::Member) {
            Value obj = target(t);
            evalArgs(e->args, *a, obj.obj()->byRefArgs());
            return obj.obj()->get(*this, t->name, *a);
        }
        Value tv = eval(t);
        evalArgs(e->args, *a, tv.isObject() && tv.ref && tv.obj()->byRefArgs());
        return indexValue(tv, *a, std::string());
    }
    // Which operands are literals: a number, date or string written out. -5 is not.
    static bool isLiteral(const Expr* e) { return e->k == Expr::Lit && e->op == Op::None && !e->lit.isEmpty() && !e->lit.isNull() && e->lit.type != Value::Type::Bool; }
    static int literals(const Expr* a, const Expr* b) { return (isLiteral(a) ? ops::LeftLit : 0) | (isLiteral(b) ? ops::RightLit : 0); }

    Value evalBinary(const Expr* e) {
        switch (e->op) {
            case Op::Concat: return evalConcat(e);
            case Op::Is: case Op::IsNot: {
                Value a = eval(e->a.get()), b = eval(e->b.get());
                if (!a.isObject()) raiseErr(424, "Object required" + quoted(e->a.get()));
                if (!b.isObject()) raiseErr(424, "Object required" + quoted(e->b.get()));
                return Value::boolean((sameObject(a, b)) == (e->op == Op::Is));
            }
            default: break;
        }
        Value ta, tb;
        const Value* pa = simple(e->a.get());
        const Value* pb = simple(e->b.get());
        if (!pa) { ta = evalV(e->a.get()); pa = &ta; pb = simple(e->b.get()); }
        if (!pb) {
            // A variable on the left is looked at when the operation happens: in
            // x + F(x) it is the value F left in x, as in VBScript.
            tb = evalV(e->b.get()); pb = &tb;
            if (pa->isObject()) { ta = valueOf(*pa); pa = &ta; }
        }
        const Value& a = *pa; const Value& b = *pb;
        switch (e->op) {
            case Op::Add:  return ops::addsub(false, a, b);
            case Op::Sub:  return ops::addsub(true, a, b);
            case Op::Mul:  return ops::mul(a, b);
            case Op::Div:  return ops::div(a, b);
            case Op::IDiv: return ops::intdiv(false, a, b);
            case Op::Mod:  return ops::intdiv(true, a, b);
            case Op::Pow:  return ops::power(a, b);
            case Op::Eq: case Op::Ne: case Op::Lt: case Op::Gt: case Op::Le: case Op::Ge: {
                if (a.isArray() || b.isArray()) errMismatch();
                if (a.isNull() || b.isNull()) return Value::null();
                const int c = ops::compare(a, b, literals(e->a.get(), e->b.get()));
                if (std::abs(c) == ops::NoNumber && e->op != Op::Eq && e->op != Op::Ne) raiseErr(13, "Type mismatch: '" + (a.isString() ? a : b).s() + "'");
                return Value::boolean(ops::decide(e->op, c));
            }
            default: return ops::logic(e->op, a, b);
        }
    }
    static bool sameObject(const Value& a, const Value& b);   // COM identity needs QueryInterface
    // a & b & c ... in one pass. Null counts as "", unless every part is Null.
    void concatParts(const Expr* e, std::vector<const Expr*>& parts) {
        do { parts.push_back(e->b.get()); e = e->a.get(); }    // `e` itself is one, whether or not in parentheses
        while (e->k == Expr::Binary && e->op == Op::Concat && !e->paren);
        parts.push_back(e);
        std::reverse(parts.begin(), parts.end());
    }
    Value evalConcat(const Expr* e) {
        std::vector<const Expr*> parts; concatParts(e, parts);
        std::string out; bool any = false;
        size_t k = 0;
        if (simple(parts[0]) && !simple(parts[1])) {           // the same rule as in evalBinary
            Value second = evalV(parts[1]);
            any = appendPart(out, parts[0]);
            if (!second.isNull()) { any = true; appendText(out, second.isString() ? second.s() : second.toStr()); }
            k = 2;
        }
        for (; k < parts.size(); ++k) any = appendPart(out, parts[k]) || any;
        return any ? Value::str(std::move(out)) : Value::null();
    }
    bool appendPart(std::string& out, const Expr* q) {
        const Value* p = simple(q);
        if (p && p->isString()) { appendText(out, p->s()); return true; }
        Value v = p ? *p : evalV(q);
        if (v.isNull()) return false;
        if (v.isString()) appendText(out, v.s()); else out += v.toStr();
        return true;
    }

    // ---- arguments ----
    // `own`: the arguments go to a procedure of the script. An object that is in no variable
    // then belongs to its parameter alone, and is gone when the procedure ends or drops it.
    void evalArgs(const std::vector<ExprP>& es, Args& out, bool refs, bool own = false) {
        out.reserve(es.size());
        for (const ExprP& ep : es) {
            const Expr* e = ep.get();
            const size_t before = anchors.size();
            if (refs && !e->paren && (e->k == Expr::Var || e->k == Expr::Index)) pushRef(e, out);
            else out.push_back(eval(e));
            if (own && anchors.size() > before && out.back().isObject() && out.back().ref == anchors.back().ref) anchors.pop_back();
        }
    }
    // a(i)(j)(k): the variable a and its index lists, outermost variable first.
    struct Path { const Expr* base = nullptr; std::vector<const Expr*> levels; };
    static Path pathOf(const Expr* e) {
        Path q;
        while (e->k == Expr::Index && !e->paren) { q.levels.push_back(e); e = e->a.get(); }
        std::reverse(q.levels.begin(), q.levels.end());
        q.base = e;
        return q;
    }
    // The variable behind a path, provided it holds an array right now.
    Value* arrayVar(const Expr* e) {
        if (e->k != Expr::Var || e->paren || isOwnName(e)) return nullptr;
        Value* v = findVar(e);
        return v && v->isArray() ? v : nullptr;
    }
    // Append an argument that may be passed ByRef: the variable or array element
    // itself when there is one, its value otherwise.
    void pushRef(const Expr* e, Args& out) {
        Value* r = nullptr;
        if (e->k == Expr::Var) {
            bool isConst = false;
            r = findVar(e, &isConst);
            if (r && isConst) r = nullptr;
            else if (!r && !isCallable(e)) r = undeclared(e);
        } else {
            Path q = pathOf(e);
            if (arrayVar(q.base)) {
                std::vector<Args> idx(q.levels.size());
                for (size_t k = 0; k < idx.size(); ++k) evalArgs(q.levels[k]->args, idx[k], false);
                Value* p = arrayVar(q.base);
                size_t k = 0;
                for (; p && k < idx.size() && p->isArray() && !idx[k].empty(); ++k) {
                    ArrayData* ad = uniqueArray(*p);
                    size_t pos = arrayPos(*ad, idx[k]);
                    out.pins.push_back(std::make_shared<ArrayPin>(p->arrPtr()));
                    p = &ad->data[pos];
                }
                if (p && k == idx.size()) r = p;
                else {                                         // an object somewhere along the way
                    Value v = p ? *p : eval(q.base);
                    for (; k < idx.size(); ++k) v = indexValue(v, idx[k], q.base->name);
                    out.push_back(std::move(v));
                    return;
                }
            }
        }
        if (!r) { out.push_back(eval(e)); return; }
        out.refs.resize(out.size(), nullptr);
        out.push_back(*r);
        out.refs.push_back(r);
    }

    // ---------------------------------------------------------- statements
    void execTop(const Block& b) { execBlock(b); }
    void noteError(const AmberError& e) {
        std::string text = e.description;
        if (!e.raised) {
            errObj->clear();
            // "Type mismatch: 'x'" is for error messages; Err.Description has no name in it.
            std::string plain = standardError(e.number);
            if (text.compare(0, plain.size() + 3, plain + ": '") == 0) text = plain;
        }
        errObj->number = e.number; errObj->source = e.source; errObj->description = text;
    }
    Flow execBlock(const Block& b) {
        pulse();                                                     // here too: a loop can be empty
        for (const StmtP& sp : b) {
            const Stmt* s = sp.get();
            const size_t mark = anchors.size();
            Flow f = Flow::Normal;
            try { f = exec(s); }
            catch (AmberError& e) {
                if (!e.line) { e.line = s->line; e.col = s->col; e.file = s->file; }
                if (!cur->resumeNext) { show(e); letGo(mark); throw; }
                noteError(e);
            }
            catch (const std::bad_alloc&)        { fail(s, 7, "Out of memory", mark); }
            catch (const std::length_error&)     { fail(s, 7, "Out of memory", mark); }
            catch (const fs::filesystem_error& e){ fail(s, 57, std::string("Device I/O error: ") + e.what(), mark); }
            letGo(mark);
            if (quitPending) quit(quitCode);
            pulse();
            if (f != Flow::Normal) return f;
        }
        return Flow::Normal;
    }
    void pulse() { if (deadline > 0 && (++tick & 255) == 0) checkDeadline(); }
    // An error that nobody is going to handle is shown at once, as VBScript does it:
    // before the locals of the procedures it leaves, and their Class_Terminate, are gone.
    void show(AmberError& e) { if (!callerResumes && !e.shown) { e.shown = true; showError(e, *this); } }
    void fail(const Stmt* s, long num, const std::string& msg, size_t mark) {
        AmberError e(num, msg);
        e.line = s->line; e.col = s->col; e.file = s->file;
        if (!cur->resumeNext) { show(e); letGo(mark); throw e; }
        noteError(e);
    }
    static bool truth(const Value& v) { return !v.isNull() && v.toBool(); }
    // The condition of If, While and Do. With On Error Resume Next in force, an
    // error here resumes with the first statement inside, as in VBScript.
    bool condition(const Expr* c, bool onError = true) {
        const size_t mark = anchors.size();
        bool yes = onError;
        if (!cur->resumeNext) yes = truth(evalV(c));
        else try { yes = truth(evalV(c)); } catch (AmberError& e) { noteError(e); }
        letGo(mark);
        return yes;
    }
    // The same for a condition on a later line than its statement: ElseIf, Loop.
    bool conditionAt(const Stmt* s, size_t k, const Expr* c, bool onError) {
        try { return condition(c, onError); }
        catch (AmberError& e) {
            if (!e.line) { e.line = s->pos2[k].first; e.col = s->pos2[k].second; e.file = s->file; }
            throw;
        }
    }
    Flow exec(const Stmt* s) {
        switch (s->k) {
            case Stmt::NopS:     return Flow::Normal;
            case Stmt::OptionS:  return Flow::Normal;
            case Stmt::OnErrorS: cur->resumeNext = s->resumeNext; errObj->clear(); return Flow::Normal;
            case Stmt::DimS:     execDim(s); return Flow::Normal;
            case Stmt::ReDimS:   execReDim(s); return Flow::Normal;
            case Stmt::ConstS:
                for (auto& c : s->consts) {
                    bool k = false; const bool local = cur->proc && c.first->slot >= 0;
                    if (local ? findVar(c.first.get(), &k) && k : c.first->defined) continue;      // it has its value already
                    if (!local && c.first->sym->live) raiseErr(1041, "Name redefined: '" + c.first->name + "'");
                    setConst(c.first.get(), eval(c.second.get()));
                    c.first->defined = true;
                }
                return Flow::Normal;
            case Stmt::Assign:
                if (s->value->k == Expr::Binary && s->value->op == Op::Concat && s->target->k == Expr::Var && appendInPlace(s)) return Flow::Normal;
                assignTo(s->target.get(), eval(s->value.get()), false);
                return Flow::Normal;
            case Stmt::SetAssign: {
                Value v = eval(s->value.get());
                if (!v.isObject()) raiseErr(424, "Object required" + quoted(s->value.get()));
                assignTo(s->target.get(), std::move(v), true);
                return Flow::Normal;
            }
            case Stmt::CallS:    execCall(s); return Flow::Normal;
            case Stmt::ExitS:    return (Flow)s->exitWhat;
            case Stmt::IfS:
                if (condition(s->cond.get())) return execBlock(s->body);
                for (size_t k = 0; k < s->elifs.size(); ++k) if (conditionAt(s, k, s->elifs[k].first.get(), true)) return execBlock(s->elifs[k].second);
                return execBlock(s->elseBody);
            case Stmt::WhileS:
                while (condition(s->cond.get())) { Flow f = execBlock(s->body); if (f != Flow::Normal) return f; }
                return Flow::Normal;
            case Stmt::DoLoopS:  return execDo(s);
            case Stmt::ForS:     return execFor(s);
            case Stmt::ForEachS: return execForEach(s);
            case Stmt::SelectS:  return execSelect(s);
            case Stmt::WithS: {
                const size_t mark = anchors.size();
                Value v;
                try {
                    v = eval(s->coll.get());
                    if (!v.isObject()) raiseErr(424, "Object required" + quoted(s->coll.get()));
                } catch (AmberError& e) {                      // resuming means entering the block
                    if (!cur->resumeNext) throw;
                    noteError(e); v = Value();
                }
                letGo(mark);
                Frame* f = cur;
                f->with.push_back(std::move(v));
                struct Pop { Frame* f; size_t n; ~Pop() { Value dead; if (f->with.size() >= n) { dead = std::move(f->with.back()); f->with.pop_back(); } } } pop{f, f->with.size()};
                return execBlock(s->body);
            }
            case Stmt::MidS:     execMid(s); return Flow::Normal;
        }
        return Flow::Normal;
    }
    std::vector<int> bounds(const std::vector<ExprP>& dims) {
        std::vector<int> up; up.reserve(dims.size());
        for (auto& e : dims) {
            long long n = evalV(e.get()).toI64();
            if (n < -1 || n > INT32_MAX - 1) raiseErr(7, "Out of memory");
            up.push_back((int)n);
        }
        return up;
    }
    // Dim itself only has work to do for arrays; the name exists already. Running
    // it again (in a loop) leaves the variable alone.
    void execDim(const Stmt* s) {
        for (const VarDecl& d : s->decls) {
            Value* v = declared(d.var.get());
            if (!d.isArray || v->isArray()) continue;
            *v = newArray(d);
        }
    }
    Value* declared(const Expr* e) {
        Slot* sl = localSlot(e);
        if (!sl && cur->proc) sl = &cur->extras[e->lname];
        if (!sl) return createVar(e);
        sl->live = true;
        return &sl->at();
    }
    Value newArray(const VarDecl& d) {
        auto ad = std::make_shared<ArrayData>();
        Value v = Value::array(ad);
        if (!d.dims.empty()) { ad->allocate(bounds(d.dims)); v.fixed = true; }
        return v;
    }
    static void lockCheck(const Value& v) {
        if (v.isArray() && (v.fixed || v.arr()->pins > 0)) raiseErr(10, "This array is fixed or temporarily locked");
    }
    void execReDim(const Stmt* s) {
        for (const VarDecl& d : s->decls) {
            if (!s->preserve && d.var->k == Expr::Var) if (Value* v = findVar(d.var.get())) lockCheck(*v);
            std::vector<int> up = bounds(d.dims);
            if (d.var->k == Expr::Member) {                    // ReDim obj.items(n), an extension
                Value obj = target(d.var.get());
                ArgList none(*this);
                Value cur2 = s->preserve ? obj.obj()->get(*this, d.var->name, *none) : Value();
                obj.obj()->set(*this, d.var->name, *none, resized(cur2, up, s->preserve), false);
                continue;
            }
            Value* v = findVar(d.var.get());
            if (!v) v = createVar(d.var.get());                // ReDim also declares
            lockCheck(*v);
            if (v->isArray() && s->preserve) { uniqueArray(*v)->resizeKeeping(up); continue; }
            Value fresh = resized(Value(), up, false);
            Value old = std::move(*v);                         // destroyed after the variable is valid again
            *v = std::move(fresh);
        }
    }
    static Value resized(const Value& old, const std::vector<int>& up, bool preserve) {
        if (preserve && old.isArray()) { Value v = old; uniqueArray(v)->resizeKeeping(up); return v; }
        auto ad = std::make_shared<ArrayData>(); ad->allocate(up);
        return Value::array(ad);
    }
    // Mid(var, start[, length]) = text. Never changes the length of the string.
    void execMid(const Stmt* s) {
        Value tv = evalV(s->target.get());
        std::string str = tv.toStr();
        long long start = evalV(s->callArgs[0].get()).toI64();
        long long len = -1;
        if (s->callArgs.size() == 2) { len = evalV(s->callArgs[1].get()).toI64(); if (len < 0) errBadCall(); }
        StrBox box(str), rep(evalV(s->value.get()).toStr());
        if (start < 1 || (size_t)start > box.length()) errBadCall();
        size_t n = std::min(rep.length(), box.length() - (size_t)start + 1);
        if (len >= 0) n = std::min(n, (size_t)len);
        size_t a = box.byteOf((size_t)start - 1), b = box.byteOf((size_t)start - 1 + n);
        assignTo(s->target.get(), Value::str(str.substr(0, a) + rep.s.substr(0, rep.byteOf(n)) + str.substr(b)), false);
    }
    // s = s & ... grows the string in place instead of copying it every time.
    bool appendInPlace(const Stmt* s) {
        std::vector<const Expr*> parts; concatParts(s->value.get(), parts);
        const Expr* first = parts[0]; const Expr* t = s->target.get();
        if (first->k != Expr::Var || first->paren || first->sym != t->sym) return false;
        bool isConst = false;
        Value* v = findVar(t, &isConst);
        if (!v || isConst || !v->isString()) return false;
        Value old = *v;
        std::string tail;
        for (size_t k = 1; k < parts.size(); ++k) appendPart(tail, parts[k]);
        v = findVar(t);                                        // running code may have moved things
        if (v && v->ref == old.ref) {
            old = Value();
            if (v->ref.use_count() == 1) {
                StrBox* bx = v->box();
                bool ascii = bx->ascii == 1 && isPlainAscii(tail.data(), tail.size());
                if (bx->s.capacity() < bx->s.size() + tail.size()) bx->s.reserve(std::max(bx->s.size() * 2, bx->s.size() + tail.size()));
                appendText(bx->s, tail);
                bx->ascii = ascii ? 1 : -1; bx->units = (size_t)-1; bx->curU = bx->curB = 0;
                return true;
            }
            old = *v;
        }
        std::string r = old.s(); appendText(r, tail);
        assignTo(t, Value::str(std::move(r)), false);
        return true;
    }
    Flow execDo(const Stmt* s) {
        while (true) {
            if (s->testPos == 1 && condition(s->cond.get(), !s->isUntil) == s->isUntil) return Flow::Normal;
            Flow f = execBlock(s->body);
            if (f == Flow::ExitDo) return Flow::Normal;
            if (f != Flow::Normal) return f;
            if (s->testPos == 2 && conditionAt(s, 0, s->cond.get(), s->isUntil) == s->isUntil) return Flow::Normal;
        }
    }
    // The start, end or step of a For loop: text counts as a number, Empty as 0.
    Value loopNumber(const Expr* e) {
        Value v = evalV(e);
        if (v.isString()) return Value::number(v.toDouble());
        return v.isEmpty() ? Value::int16(0) : v;
    }
    // With On Error Resume Next in force, a loop whose first line fails still runs
    // its body once and reports an error of its own at the end, as in VBScript.
    Flow failedLoop(const Stmt* s, const AmberError& e, long number, const char* text) {
        if (!cur->resumeNext) throw AmberError(e);
        noteError(e);
        Flow f = execBlock(s->body);
        if (f == Flow::ExitFor) return Flow::Normal;
        if (f != Flow::Normal) return f;
        raiseErr(number, text);
    }
    // What the first line of these statements made on its way is gone before the body starts.
    Flow execFor(const Stmt* s) {
        const size_t mark = anchors.size();
        Value from, to, step = Value::int16(1);
        try {
            from = loopNumber(s->fromE.get()); to = loopNumber(s->toE.get());
            if (s->stepE) step = loopNumber(s->stepE.get());
            if (from.isNull() || to.isNull() || step.isNull()) errNull();
            // The counter has the type that suits all three from the start: For i = 1 To 70000 counts in Longs.
            if (!from.isDate()) {
                auto zero = [](const Value& v) { return v.isDate() ? Value::date(0) : ops::addsub(true, v, v); };
                from = ops::addsub(false, from, ops::addsub(false, ops::addsub(false, zero(from), zero(to)), zero(step)));
            }
            assignTo(s->target.get(), Value(from), false);
        } catch (AmberError& e) {
            if (e.number == 501) return failedLoop(s, e, 501, "Illegal assignment");
            return failedLoop(s, e, 92, "For loop not initialized");
        }
        letGo(mark);
        Value* v = findVar(s->target.get());
        if (!v) raiseErr(501, "Illegal assignment: '" + s->target->name + "'");
        const double lim = to.toDouble(), stepD = step.toDouble();
        bool ints = from.type == Value::Type::Int && from.isub != Value::ISub::Byte && step.isIntish() && to.isIntish();
        long long limI = ints ? to.toI64() : 0, stepI = ints ? step.toI64() : 0;
        while (true) {
            if (ints && v->type == Value::Type::Int) { if (stepI >= 0 ? v->i > limI : v->i < limI) break; }
            else { double x = valueOf(*v).toDouble(); if (stepD >= 0 ? x > lim : x < lim) break; }
            Flow f = execBlock(s->body);
            if (f == Flow::ExitFor) break;
            if (f != Flow::Normal) return f;
            if (ints && v->type == Value::Type::Int) *v = intLadder(v->i + stepI, v->isub != Value::ISub::Long && step.isNarrowInt());
            else storeValue(*v, ops::addsub(false, v->isString() ? Value::number(v->toDouble()) : valueOf(*v), step));
        }
        return Flow::Normal;
    }
    Flow execForEach(const Stmt* s) {
        const size_t mark = anchors.size();
        const Expr* lv = s->target.get();
        Flow result = Flow::Normal; bool left = false;
        auto body = [&](const Value& item) {
            assignTo(lv, Value(item), item.isObject());
            Flow f = execBlock(s->body);
            if (f == Flow::Normal) return true;
            left = true;
            if (f != Flow::ExitFor) result = f;
            return false;
        };
        Value coll;
        try {
            coll = eval(s->coll.get());
            if (!coll.isArray() && !(coll.isObject() && coll.ref)) raiseErr(451, "Object not a collection" + (coll.isObject() ? quoted(s->coll.get()) : std::string()));
        } catch (AmberError& e) { return failedLoop(s, e, 451, "Object not a collection"); }
        letGo(mark);
        if (coll.isArray()) {
            ArrayPin pin(coll.arrPtr());
            coll = Value();                                    // the loop sees changes made to the array
            const std::vector<int> up = pin.p->uppers, low = pin.p->lowers.empty() ? std::vector<int>(up.size(), 0) : pin.p->lowers;
            std::vector<int> at = low;
            for (size_t i = 0, n = pin.p->data.size(); i < n && i < pin.p->data.size(); ++i) {
                Value item = pin.p->data[up.size() < 2 ? i : pin.p->flatIndex(at.data(), at.size())];
                if (!body(item)) break;
                for (size_t k = 0; k < at.size() && ++at[k] > up[k]; ++k) at[k] = low[k];      // the first index runs fastest
            }
        } else {
            anchor(coll);
            ObjectPtr hold = coll.objPtr();
            if (!hold->enumerate(*this, body)) return failedLoop(s, AmberError(438, "Object doesn't support this property or method" + quoted(s->coll.get())), 451, "Object not a collection");
        }
        if (!left) assignTo(lv, Value(), false);               // it ends up Empty, as in VBScript
        return result;
    }
    Flow execSelect(const Stmt* s) {
        const size_t mark = anchors.size();
        auto branch = [&](const Block& b) { letGo(mark); return execBlock(b); };
        auto against = [&](const Value& v, const Value& x, const ExprP& e) { return ops::compare(v, x, isLiteral(e.get()) ? ops::RightLit : 0); };
        Value v = evalV(s->coll.get());
        const CaseClause* other = nullptr;
        for (const CaseClause& cc : s->cases) {
            if (cc.isElse) { if (!other) other = &cc; continue; }
            for (const CaseTest& t : cc.tests) {
                bool match = false;
                try {
                    const Value x = evalV(t.e1.get()), hi = t.k == CaseTest::Range ? evalV(t.e2.get()) : Value();
                    if (v.isNull() || x.isNull() || hi.isNull()) continue;
                    const int c = against(v, x, t.e1);         // what stands behind Select Case is never a literal
                    if (t.k == CaseTest::Range) match = c >= 0 && against(v, hi, t.e2) <= 0;
                    else if (t.k == CaseTest::Is) match = ops::decide(t.op, c) && (std::abs(c) != ops::NoNumber || t.op == Op::Ne);
                    else match = c == 0;
                }
                catch (AmberError& e) {                        // resuming means entering that very Case
                    if (!cur->resumeNext) throw;
                    noteError(e);
                    match = true;
                }
                if (match) return branch(cc.body);
            }
        }
        return other ? branch(other->body) : Flow::Normal;
    }
    void execCall(const Stmt* s) {
        const Expr* c = s->callee.get();
        ArgList a(*this);
        if (c->k == Expr::Var) {
            if (isOwnName(c)) {
                evalArgs(s->callArgs, *a, true, true);
                if (cur->self) callProc(cur->proc, *a, cur->self); else callNamed(c, *a);
                return;
            }
            if (Value* v = findVar(c)) {
                Value hold = *v;
                evalArgs(s->callArgs, *a, hold.isObject() && hold.ref && hold.obj()->byRefArgs());
                if (!hold.isObject() && !(hold.isArray() && !a->empty())) raiseErr(13, "Type mismatch: '" + c->name + "'");
                indexValue(hold, *a, c->name);
                return;
            }
            if (!isCallable(c)) {
                if (c->strict) raiseErr(500, "Variable is undefined: '" + c->name + "'");
                raiseErr(13, "Type mismatch: '" + c->name + "'");
            }
            const bool refs = takesRefs(c, true);
            evalArgs(s->callArgs, *a, refs, refs);
            callNamed(c, *a);
            return;
        }
        if (c->k == Expr::Member) {
            Value obj = target(c);
            evalArgs(s->callArgs, *a, obj.obj()->byRefArgs());
            obj.obj()->get(*this, c->name, *a);
            return;
        }
        Value v = eval(c);
        if (c->k == Expr::New || (s->callArgs.empty() && c->k != Expr::Index)) return;
        evalArgs(s->callArgs, *a, v.isObject() && v.ref && v.obj()->byRefArgs());
        if (!a->empty() || v.isObject()) indexValue(v, *a, std::string());
    }

    // ---------------------------------------------------------- assignment
    // Without Set, an object on the right stands for its default value.
    void toLetValue(Value& v, bool isSet) { if (!isSet && v.isObject()) { Value d = letValue(v); v = std::move(d); } }
    void setMember(const ObjectPtr& o, const std::string& name, Args& a, const Value& v, bool isSet) {
        if (isSet || !v.isObject() || o->takesObjects()) { o->set(*this, name, a, v, isSet); return; }
        Value d;
        try { d = valueOf(v); } catch (AmberError&) { errMismatch(); }
        o->set(*this, name, a, d, false);
    }
    void assignTo(const Expr* t, Value&& val, bool isSet) {
        Value v = std::move(val);
        switch (t->k) {
            case Expr::Var: {
                toLetValue(v, isSet);
                bool isConst = false;
                Value* d = findVar(t, &isConst);
                if (isConst) raiseErr(501, "Illegal assignment: '" + t->name + "'");
                if (!d) {
                    if (ClassInstance* self = cur->self) {
                        int m = memberOf(t, self->cls.get());
                        if (m >= 0) { ArgList none(*this); memberSet(self, m, t->name, *none, v, isSet); return; }
                    }
                    if (t->lname == "err") {                                      // Err = 5 is Err.Number = 5
                        ArgList none(*this);
                        setMember(t->sym->bconst.objPtr(), std::string(), *none, v, isSet);
                        return;
                    }
                    if (procOf(t->lname, t->sym) || (t->sym->bi && !t->sym->hasConst) || (t->sym->hasConst && t->sym->bconst.isObject())) raiseErr(501, "Illegal assignment: '" + t->name + "'");
                    d = undeclared(t);
                }
                Value old = std::move(*d);                     // its destructor may run script code
                storeValue(*d, std::move(v));
                return;
            }
            case Expr::Member: {
                Value obj = target(t);
                ArgList none(*this);
                setMember(obj.objPtr(), t->name, *none, v, isSet);
                return;
            }
            case Expr::Index: {
                const Expr* c = t->a.get();
                ArgList a(*this);
                if (c->k == Expr::Member) {
                    Value obj = target(c);
                    evalArgs(t->args, *a, false);
                    setMember(obj.objPtr(), c->name, *a, v, isSet);
                    return;
                }
                // arr(i) = v, arr(i)(j) = v, and d("k")(j) = v or o.list(i)(j) = v: an array that is an item
                // of a Dictionary or List, or a field, is changed there. (VBScript changes a copy, in vain.)
                Path q = pathOf(t);
                const Expr* b = q.base;
                const bool field = b->k == Expr::Member && q.levels.size() > 1;
                auto root = [&]() -> Value* {
                    Value* v = b->k == Expr::Var && !b->paren && !isOwnName(b) ? findVar(b) : nullptr;
                    return v && (v->isArray() || (v->isObject() && v->ref && q.levels.size() > 1)) ? v : nullptr;
                };
                if (field || root()) {
                    const Value owner = field ? target(b) : Value();
                    std::vector<Args> idx(q.levels.size() - 1);
                    for (size_t k = 0; k < idx.size(); ++k) evalArgs(q.levels[k]->args, idx[k], false);
                    evalArgs(t->args, *a, false);
                    Value tmp; Value* p = nullptr;
                    auto walk = [&] {
                        size_t k = 0;
                        auto item = [&](const Value& o, const std::string& name, const std::string& lname) {
                            const ObjectPtr hold = o.objPtr();
                            p = hold->slot(*this, lname, idx[k]);
                            if (!p) { Value next = hold->get(*this, name, idx[k]); tmp = std::move(next); p = &tmp; }
                            ++k;
                        };
                        if (field) item(owner, b->name, b->lname); else p = root();
                        if (!p) errMismatch();
                        while (k < idx.size()) {
                            if (p->isArray() && !idx[k].empty()) { ArrayData* ad = uniqueArray(*p); p = &ad->data[arrayPos(*ad, idx[k++])]; }
                            else if (p->isObject() && p->ref) { anchor(*p); item(Value(*p), std::string(), std::string()); }
                            else { Value next = indexValue(*p, idx[k++], b->name); tmp = std::move(next); p = &tmp; }
                        }
                    };
                    walk();
                    if (p->isArray() && !isSet && v.isObject()) { toLetValue(v, isSet); walk(); }      // that may have run script code
                    if (p->isArray()) {
                        ArrayData* ad = uniqueArray(*p);
                        Value& el = ad->data[arrayPos(*ad, *a)];
                        Value old = std::move(el);
                        storeValue(el, std::move(v));
                    } else if (p->isObject() && p->ref) {
                        Value hold = *p;
                        anchor(hold);
                        setMember(hold.objPtr(), std::string(), *a, v, isSet);
                    } else raiseErr(13, "Type mismatch: '" + b->name + "'");
                    return;
                }
                if (c->k == Expr::Var && !findVar(c)) {
                    evalArgs(t->args, *a, false);
                    if (ClassInstance* self = cur->self) {
                        int m = memberOf(c, self->cls.get());
                        if (m >= 0) { memberSet(self, m, c->name, *a, v, isSet); return; }
                    }
                    if (c->strict && !isCallable(c)) raiseErr(500, "Variable is undefined: '" + c->name + "'");
                    raiseErr(13, "Type mismatch: '" + c->name + "'");
                }
                Value tv = eval(c);
                evalArgs(t->args, *a, false);
                if (tv.isObject()) {
                    if (!tv.ref) raiseErr(13, "Type mismatch" + quoted(c));
                    anchor(tv);
                    setMember(tv.objPtr(), std::string(), *a, v, isSet);
                    return;
                }
                if (tv.isArray()) return;                      // an element of a temporary copy
                raiseErr(13, "Type mismatch" + quoted(c));
            }
            default: raiseErr(501, "Illegal assignment");
        }
    }
};

Value Interpreter::callProc(Proc* f, Args& a, ClassInstance* self) {
    stackCheck();
    if (a.size() != f->params.size()) errArgCount(f->name);
    FramePush fp(*this);
    Frame& fr = *fp.f;
    fr.proc = f; fr.self = self; fr.locals = f->home.lock();
    if (self) fr.pin = self->shared_from_this();
    size_t n = f->slotName.size();
    fr.slots.resize(n);
    for (size_t k = 0; k < n; ++k) fr.slots[k].live = f->declared[k] != 0;
    for (size_t k = 0; k < a.size(); ++k) {
        const Param& pm = f->params[k];
        Slot& s = fr.slots[(size_t)pm.slot];
        Value* r = pm.byVal ? nullptr : a.refAt(k);
        if (r) { s.ref = r; a[k] = Value(); }                  // drop our copy: the callee may write to the array
        else storeValue(s.v, std::move(a[k]));
    }
    for (auto& c : f->consts) if (isConstant(c.second.get())) try { setConst(c.first.get(), eval(c.second.get())); } catch (AmberError&) { }
    execBlock(f->body);
    if (f->retSlot < 0) return Value::empty();
    Value ret = std::move(fr.slots[(size_t)f->retSlot].v);
    ret.fixed = false;
    return kept(std::move(ret));
}
Value Interpreter::callBuiltin(const Builtin& b, Args& a) {
    if ((int)a.size() < b.minArgs || (b.maxArgs >= 0 && (int)a.size() > b.maxArgs)) errArgCount(b.name);
    if (!b.raw) for (size_t k = 0; k < a.size(); ++k) {
        if (a[k].isObject()) a[k] = valueOf(a[k]);
        else if (a[k].isMissing() && (int)k < b.minArgs) raiseErr(449, std::string("Argument not optional: '") + b.name + "'");
    }
    return b.fn(*this, a);
}

// ---------------------------------------------------------- script classes
Value Interpreter::newInstance(const std::shared_ptr<ClassInfo>& ci) {
    // The deleter runs Class_Terminate while the object is still whole.
    Interpreter* in = this;
    std::shared_ptr<ClassInstance> obj(new ClassInstance(), [in](ClassInstance* p) { in->runTerminator(p); });
    obj->cls = ci;
    obj->fields.resize((size_t)ci->nFields);
    for (const ClassMember& m : ci->members)
        if (m.k == ClassMember::Field && m.decl.isArray) obj->fields[(size_t)m.field] = newArray(m.decl);
    if (ci->terminate) { obj->serial = ++lastSerial; endings[obj->serial] = obj; }
    Value v = Value::object(obj);
    if (ci->initialize) {
        ArgList none(*this);
        try { callProc(ci->initialize.get(), *none, obj.get()); }
        catch (QuitSignal&) { unborn.push_back(v); throw; }                  // it still gets its Class_Terminate
        catch (AmberError& e) {
            // On Error Resume Next asks to go on: with the object as far as it got, and Err tells.
            // Without it the script ends here, as after any error. (VBScript shows it and goes on.)
            if (callerResumes || cur->resumeNext) { noteError(e); return v; }
            Asking quietly(*this);
            v = Value(); obj.reset();                                        // its Class_Terminate can clean up; an error there would only follow from this one
            throw;
        }
    }
    return v;
}
// Run Class_Terminate, once. An error in it is shown, or ends up in Err when On Error
// Resume Next is in force around it, and then the script goes on.
void Interpreter::sayGoodbye(ClassInstance* ci) {
    if (!ci->serial) return;
    endings.erase(ci->serial);
    ci->serial = 0;
    if (down || quitting) return;
    ArgList none(*this);
    try { callProc(ci->cls->terminate.get(), *none, ci); }
    catch (AmberError& e) { if (!e.shown) noteError(e); }
    catch (QuitSignal& q) { quitPending = true; quitCode = q.code; quitting = false; }
    catch (...) { }
}
void Interpreter::runTerminator(ClassInstance* ci) {
    std::weak_ptr<IObject> check;
    if (ci->serial) {
        // Give it an owner again, so that Me works while Class_Terminate runs.
        std::shared_ptr<ClassInstance> me(ci, [](ClassInstance*) { });
        sayGoodbye(ci);
        check = me;
        me.reset();
    }
    if (!check.expired()) return;                              // it stored a reference to itself: leave it be
    try { disposeValues(ci->fields); } catch (...) { }
    delete ci;
}
Value Interpreter::memberGet(ClassInstance* self, int m, const std::string& name, Args& a) {
    const ClassMember& cm = self->cls->members[(size_t)m];
    switch (cm.k) {
        case ClassMember::Field: {
            Value v = self->fields[(size_t)cm.field];
            if (!a.empty() && !v.isArray() && !v.isObject()) errMember(name);          // nothing to index
            return a.empty() ? v : indexValue(v, a, name);
        }
        case ClassMember::Constant: { Value v = eval(cm.value.get()); return a.empty() ? v : indexValue(v, a, name); }
        case ClassMember::Method:   return callProc(cm.method.get(), a, self);
        case ClassMember::Property: break;
    }
    if (!cm.get) errMember(name);
    if (!a.empty() && cm.get->params.empty()) {                // a property holding an array or object
        ArgList none(*this);
        Value v = callProc(cm.get.get(), *none, self);
        if (!v.isArray() && !v.isObject()) errArgCount(name);
        return indexValue(v, a, name);
    }
    return callProc(cm.get.get(), a, self);
}
void Interpreter::memberSet(ClassInstance* self, int m, const std::string& name, Args& a, const Value& val, bool isSet) {
    const ClassMember& cm = self->cls->members[(size_t)m];
    Value v = val;
    if (cm.k == ClassMember::Field) toLetValue(v, isSet);      // Property Let gets an object as it is
    if (cm.k == ClassMember::Field) {
        Value& f = self->fields[(size_t)cm.field];
        if (a.empty()) { Value old = std::move(f); storeValue(f, v); return; }
        if (f.isArray()) {
            ArrayData* ad = uniqueArray(f);
            Value& el = ad->data[arrayPos(*ad, a)];
            Value old = std::move(el); storeValue(el, v);
            return;
        }
        if (f.isObject() && f.ref) { ObjectPtr hold = f.objPtr(); setMember(hold, std::string(), a, v, isSet); return; }
        errMember(name);
    }
    if (cm.k == ClassMember::Property) {
        if (const ProcP& f = cm.setter(isSet, v.isObject())) {
            ArgList all(*this);
            for (size_t k = 0; k < a.size(); ++k) all->push_back(a[k]);
            all->push_back(v);
            callProc(f.get(), *all, self);
            return;
        }
        if (!a.empty() && cm.get && cm.get->params.empty()) {  // obj.Items("x") = v, Items being an object
            ArgList none(*this);
            Value h = callProc(cm.get.get(), *none, self);
            if (h.isObject() && h.ref) { ObjectPtr hold = h.objPtr(); setMember(hold, std::string(), a, v, isSet); return; }
        }
    }
    if (cm.k == ClassMember::Constant || (cm.k == ClassMember::Method && a.empty())) raiseErr(501, "Illegal assignment: '" + name + "'");
    errMember(name);
}
// Access from outside: private members do not exist there. `how`: 0 get, 1 let, 2 set.
static int publicMember(const Interpreter& in, const ClassInstance* self, const std::string& name, int how) {
    int m = name.empty() ? self->cls->defaultMember : self->cls->find(toLower(name));
    if (m < 0) errMember(name);
    const ClassMember& cm = self->cls->members[(size_t)m];
    const ProcP& f = how == 0 ? cm.get : cm.setter(how == 2, true);
    bool priv = cm.k == ClassMember::Property ? (f && f->isPrivate) : cm.isPrivate;
    if (priv && !(in.currentSelf() && in.currentSelf()->cls == self->cls)) errMember(name);
    return m;
}
Value ClassInstance::get(Interpreter& in, const std::string& name, Args& args) {
    ObjectPtr hold = shared_from_this();
    int m = publicMember(in, this, name, 0);
    return in.memberGet(this, m, cls->members[(size_t)m].name, args);
}
void ClassInstance::set(Interpreter& in, const std::string& name, Args& args, const Value& val, bool isSet) {
    ObjectPtr hold = shared_from_this();
    int m = publicMember(in, this, name, isSet ? 2 : 1);
    in.memberSet(this, m, cls->members[(size_t)m].name, args, val, isSet);
}
Value* ClassInstance::slot(Interpreter& in, const std::string& lname, Args& args) {
    const int m = lname.empty() ? -1 : cls->find(lname);
    if (m < 0) return nullptr;
    const ClassMember& cm = cls->members[(size_t)m];
    if (cm.k != ClassMember::Field || (cm.isPrivate && !(in.currentSelf() && in.currentSelf()->cls == cls))) return nullptr;
    Value& f = fields[(size_t)cm.field];
    if (args.empty()) return &f;
    if (f.isObject() && f.ref) return f.obj()->slot(in, std::string(), args);
    if (!f.isArray()) return nullptr;
    ArrayData* ad = uniqueArray(f);
    return &ad->data[in.arrayPos(*ad, args)];
}
bool ClassInstance::tryDefault(Interpreter& in, Value& out) {
    if (cls->defaultMember < 0) return false;
    Args none;
    out = get(in, std::string(), none);
    return true;
}
// ---- function reference (GetRef) ----
struct FuncRefObject : IObject {
    ProcP proc; const Builtin* bi = nullptr;
    std::string typeName() const override { return "Object"; }
    bool byRefArgs() const override { return true; }
    Value get(Interpreter& in, const std::string& name, Args& args) override {
        if (!name.empty()) errMember(name);
        return bi ? in.callBuiltin(*bi, args) : in.callProc(proc.get(), args, nullptr);
    }
    bool tryDefault(Interpreter& in, Value& out) override { Args none; out = get(in, std::string(), none); return true; }     // x = ref calls it
};
Value Interpreter::makeFuncRef(const std::string& name) {
    Sym* y = symbol(name);
    auto f = std::make_shared<FuncRefObject>();
    if (ProcP p = procOf(toLower(name), y)) f->proc = p;
    else if (y->bi) f->bi = y->bi;
    else errBadCall();
    return Value::object(f);
}
// End of the script: Class_Terminate of every object there is, oldest first and with
// all the others still intact. Only then do the variables go.
void Interpreter::shutDown() {
    if (down) return;
    quitting = false; cur->resumeNext = false;
    letGo(0);
    const bool wasPending = quitPending;
    quitPending = false;
    std::vector<std::shared_ptr<ClassInstance>> rest;          // some may keep each other alive in a circle
    for (int k = 0; !endings.empty() && !quitPending && k < 1000000; ++k) {      // Amber.Quit in one of them is the end
        rest.push_back(endings.begin()->second.lock());
        if (rest.back()) sayGoodbye(rest.back().get()); else endings.erase(endings.begin());
    }
    quitPending = quitPending || wasPending;
    down = true;
    { std::vector<Value> dead; dead.swap(unborn); }
    for (size_t k = 0; k < syms.order.size(); ++k) {
        Value dead = std::move(syms.order[k]->v);
        syms.order[k]->v = Value();
    }
    for (auto& o : rest) if (o) { std::vector<Value> dead; dead.swap(o->fields); o->fields.resize(dead.size()); disposeValues(dead); }
    rest.clear();
    for (Args* a : argPool) delete a;
    argPool.clear();
}

// Capital and small letters. These are the pairs Windows knows, and so VBScript, as
// ranges of capitals: the first, the last, the distance to the small letter, and
// whether every character counts or only every second one.
static const struct { unsigned short first, last; int dist; unsigned short step; } kCapitals[] = {
    {0xC0,0xD6,32,1},{0xD8,0xDE,32,1},{0x100,0x12E,1,2},{0x132,0x136,1,2},{0x139,0x147,1,2},{0x14A,0x176,1,2},{0x178,0x178,-121,1},{0x179,0x17D,1,2},
    {0x181,0x181,210,1},{0x182,0x184,1,2},{0x186,0x186,206,1},{0x187,0x187,1,1},{0x189,0x18A,205,1},{0x18B,0x18B,1,1},{0x18E,0x18E,79,1},
    {0x18F,0x18F,202,1},{0x190,0x190,203,1},{0x191,0x191,1,1},{0x193,0x193,205,1},{0x194,0x194,207,1},{0x196,0x196,211,1},{0x197,0x197,209,1},
    {0x198,0x198,1,1},{0x19C,0x19C,211,1},{0x19D,0x19D,213,1},{0x19F,0x19F,214,1},{0x1A0,0x1A4,1,2},{0x1A6,0x1A6,218,1},{0x1A7,0x1A7,1,1},
    {0x1A9,0x1A9,218,1},{0x1AC,0x1AC,1,1},{0x1AE,0x1AE,218,1},{0x1AF,0x1AF,1,1},{0x1B1,0x1B2,217,1},{0x1B3,0x1B5,1,2},{0x1B7,0x1B7,219,1},
    {0x1B8,0x1B8,1,1},{0x1BC,0x1BC,1,1},{0x1C4,0x1C4,2,1},{0x1C7,0x1C7,2,1},{0x1CA,0x1CA,2,1},{0x1CD,0x1DB,1,2},{0x1DE,0x1EE,1,2},{0x1F1,0x1F1,2,1},
    {0x1F4,0x1F4,1,1},{0x1F6,0x1F6,-97,1},{0x1F7,0x1F7,-56,1},{0x1F8,0x21E,1,2},{0x220,0x220,-130,1},{0x222,0x232,1,2},{0x23A,0x23A,10795,1},
    {0x23B,0x23B,1,1},{0x23D,0x23D,-163,1},{0x23E,0x23E,10792,1},{0x241,0x241,1,1},{0x243,0x243,-195,1},{0x244,0x244,69,1},{0x245,0x245,71,1},
    {0x246,0x24E,1,2},{0x370,0x372,1,2},{0x376,0x376,1,1},{0x386,0x386,38,1},{0x388,0x38A,37,1},{0x38C,0x38C,64,1},{0x38E,0x38F,63,1},
    {0x391,0x3A1,32,1},{0x3A3,0x3AB,32,1},{0x3CF,0x3CF,8,1},{0x3D8,0x3EE,1,2},{0x3F7,0x3F7,1,1},{0x3F9,0x3F9,-7,1},{0x3FA,0x3FA,1,1},
    {0x3FD,0x3FF,-130,1},{0x400,0x40F,80,1},{0x410,0x42F,32,1},{0x460,0x480,1,2},{0x48A,0x4BE,1,2},{0x4C0,0x4C0,15,1},{0x4C1,0x4CD,1,2},
    {0x4D0,0x522,1,2},{0x531,0x556,48,1},{0x10A0,0x10C5,7264,1},{0x1E00,0x1E94,1,2},{0x1EA0,0x1EFE,1,2},{0x1F08,0x1F0F,-8,1},{0x1F18,0x1F1D,-8,1},
    {0x1F28,0x1F2F,-8,1},{0x1F38,0x1F3F,-8,1},{0x1F48,0x1F4D,-8,1},{0x1F59,0x1F5F,-8,2},{0x1F68,0x1F6F,-8,1},{0x1F88,0x1F8F,-8,1},
    {0x1F98,0x1F9F,-8,1},{0x1FA8,0x1FAF,-8,1},{0x1FB8,0x1FB9,-8,1},{0x1FBA,0x1FBB,-74,1},{0x1FBC,0x1FBC,-9,1},{0x1FC8,0x1FCB,-86,1},
    {0x1FCC,0x1FCC,-9,1},{0x1FD8,0x1FD9,-8,1},{0x1FDA,0x1FDB,-100,1},{0x1FE8,0x1FE9,-8,1},{0x1FEA,0x1FEB,-112,1},{0x1FEC,0x1FEC,-7,1},
    {0x1FF8,0x1FF9,-128,1},{0x1FFA,0x1FFB,-126,1},{0x1FFC,0x1FFC,-9,1},{0x2132,0x2132,28,1},{0x2160,0x216F,16,1},{0x2183,0x2183,1,1},
    {0x24B6,0x24CF,26,1},{0x2C00,0x2C2E,48,1},{0x2C60,0x2C60,1,1},{0x2C62,0x2C62,-10743,1},{0x2C63,0x2C63,-3814,1},{0x2C64,0x2C64,-10727,1},
    {0x2C67,0x2C6B,1,2},{0x2C6D,0x2C6D,-10780,1},{0x2C6E,0x2C6E,-10749,1},{0x2C6F,0x2C6F,-10783,1},{0x2C72,0x2C72,1,1},{0x2C75,0x2C75,1,1},
    {0x2C80,0x2CE2,1,2},{0xA640,0xA65E,1,2},{0xA662,0xA66C,1,2},{0xA680,0xA696,1,2},{0xA722,0xA72E,1,2},{0xA732,0xA76E,1,2},{0xA779,0xA77B,1,2},
    {0xA77D,0xA77D,-35332,1},{0xA77E,0xA786,1,2},{0xA78B,0xA78B,1,1},{0xFF21,0xFF3A,32,1}};
// On characters, not bytes: letters with an accent change too.
static unsigned long foldCp(unsigned long cp, bool up) {
    if (cp < 0x80) return up ? (cp >= 'a' && cp <= 'z' ? cp - 32 : cp) : (cp >= 'A' && cp <= 'Z' ? cp + 32 : cp);
    struct Tables {
        std::vector<char16_t> to[2];
        Tables() {
            for (auto& t : to) { t.resize(0x10000); for (size_t k = 0; k < t.size(); ++k) t[k] = (char16_t)k; }
            for (const auto& r : kCapitals) for (unsigned c = r.first; c <= r.last; c += r.step) {
                const char16_t small = (char16_t)((int)c + r.dist);
                to[0][c] = small; to[1][small] = (char16_t)c;
            }
        }
    };
    static const Tables t;
    return cp < 0x10000 ? t.to[up ? 1 : 0][cp] : cp;
}
static std::string foldCase(const std::string& t, bool up) {
    std::string o; o.reserve(t.size());
    for (size_t i = 0; i < t.size(); ) {
        unsigned char c = (unsigned char)t[i];
        if (c < 0x80) {
            o += (char)(up ? (c >= 'a' && c <= 'z' ? c - 32 : c) : (c >= 'A' && c <= 'Z' ? c + 32 : c));
            ++i;
        } else { size_t a = i; unsigned long cp = utf8Next(t, i), f = foldCp(cp, up); if (f == cp) o.append(t, a, i - a); else utf8Append(o, f); }
    }
    return o;
}

// ============================================================ NATIVE OBJECTS
// ---- platform services, implemented near the end of the file ----
#ifdef _WIN32
static const char* const kEol = "\r\n";
#else
static const char* const kEol = "\n";
#endif
static std::string g_hostExe;                                        // full path of the running interpreter
static std::string hostExePath();
static void outWrite(int which, const std::string& text);            // 1 stdout, 2 stderr; it goes out at once
static bool stdinRead(std::string& text);                            // a line or a block; false at the end
static void sleepMs(long long ms);

struct ChildProcess {                                                // Shell.Exec
    virtual ~ChildProcess() = default;
    virtual bool read(int which, std::string& bytes) = 0;            // 1 or 2; waits; false at the end
    virtual void write(const std::string& bytes) = 0;                // raises when the process is gone
    virtual void closeInput() = 0;
    virtual bool running() = 0;
    virtual int  exitCode() = 0;
    virtual long id() = 0;
    virtual void terminate() = 0;
};
static std::shared_ptr<ChildProcess> processStart(const std::string& cmd);            // raises when it cannot
static int processRun(const std::string& cmd, int style, bool hasStyle, bool wait);
static std::string childText(const std::string& bytes);              // console program output -> UTF-8
static std::string childBytes(const std::string& text);

static bool envGet(const std::string& scope, const std::string& name, std::string& out);
static void envSet(const std::string& scope, const std::string& name, const std::string* value);   // null removes
static std::vector<std::string> envAll(const std::string& scope);    // "NAME=VALUE"
static Value regRead(const std::string& key);
static void  regWrite(const std::string& key, const Value& v, const std::string& type);
static void  regDelete(const std::string& key);
static std::vector<std::string> specialFolderNames();
static std::string specialFolder(const std::string& name);
static ObjectPtr makeShortcut(const std::string& path);
static bool appActivate(const Value& target);
static bool logEvent(int type, const std::string& text);
static void sendKeys(const std::string& keys);

// ---- small helpers ----
static double nowTick() {                                            // seconds, for time limits
    return std::chrono::duration<double>(std::chrono::steady_clock::now().time_since_epoch()).count();
}
static const Value& need(Args& a, size_t k, const std::string& member) {
    if (!a.has(k)) { if (member.empty()) errMember(member); errArgCount(member); }          // d() has a number of its own
    return a[k];
}
// A plain value as an object's method wants it. An object without a value of its own
// fits nowhere there, and neither does Null.
static Value plainOrNull(Interpreter& in, const Value& v) {
    if (!v.isObject()) return v;
    try { return in.valueOf(v); }
    catch (AmberError& e) { if (e.number == 91 || e.number == 438 || e.number == 450) errMismatch(); throw; }
}
static Value plain(Interpreter& in, const Value& v0) {
    Value v = plainOrNull(in, v0);
    if (v.isNull()) errMismatch();
    return v;
}
// Too many arguments are error 450, or 451 for a member that takes none, as in VBScript.
// `more` lists the members that take more than one, each followed by how many.
static void limitArgs(const Args& a, const std::string& n, const std::string& name, const char* more) {
    if (a.empty() || (a.size() == 1 && n.empty())) return;
    if (a.size() == 1) {
        if (isPlainProperty(n) || n == "close" || n == "gettempname" || n == "readall" || n == "readline" || n == "removeall" || n == "skipline" || n == "terminate")
            raiseErr(451, "Object not a collection: '" + name + "'");
        return;
    }
    size_t most = 1;
    for (const char* p = n.empty() ? "" : more; *p && (p = std::strstr(p, n.c_str())) != nullptr; ++p)
        if ((p == more || p[-1] == ' ') && isDigitC(p[n.size()])) { most = (size_t)(p[n.size()] - '0'); break; }
    if (a.size() > most) errArgCount(name);
}
static const Value& notNull(const Value& v) { if (v.isNull()) errMismatch(); return v; }                 // for x.Name = v
static std::string needStr(Interpreter& in, Args& a, size_t k, const std::string& member) { return plain(in, need(a, k, member)).toStr(); }
static long long needInt(Interpreter& in, Args& a, size_t k, const std::string& member) { return plain(in, need(a, k, member)).toI64(); }
static bool optBool(Interpreter& in, Args& a, size_t k, bool dflt) { return a.has(k) ? plain(in, a[k]).toBool() : dflt; }
static std::string optStr(Interpreter& in, Args& a, size_t k, const std::string& dflt = std::string()) { return a.has(k) ? plain(in, a[k]).toStr() : dflt; }
static long long optInt(Interpreter& in, Args& a, size_t k, long long dflt) { return a.has(k) ? plain(in, a[k]).toI64() : dflt; }
// Nothing more to say about a string argument than "" for Null.
static std::string plainText(Interpreter& in, const Value& v) { return v.isNull() ? std::string() : in.textOf(v); }
// The text to write to a stream. Null, from a database for one, is an empty text, as in "" & x; VBScript has an error 13.
static std::string streamText(Interpreter& in, Args& a) {
    const Value v = a.has(0) ? plainOrNull(in, a[0]) : Value();
    return v.isNull() ? std::string() : v.toStr();
}

// ------------------------------------------------------------ text streams
// Sequential text input with the interface of VBScript's TextStream. `buf`
// holds what was fetched and `pos` how far it has been read; more() fetches.
class TextSource {
public:
    std::string buf;
    size_t pos = 0;
    long line = 1, column = 1;
    virtual ~TextSource() = default;
    virtual bool more() { return false; }                            // append to buf; false: nothing left
    virtual bool mayGrow() const { return false; }                   // ... for now: ask again later
    virtual bool quietEnd() const { return false; }                  // reading at the end gives "" instead of an error

    bool atEnd() { return pos >= buf.size() && !fetch(); }
    void pastEnd() const { if (!quietEnd()) raiseErr(62, "Input past end of file"); }
    std::string readLine() {
        if (atEnd()) { pastEnd(); return std::string(); }
        size_t from = pos, nl;
        while ((nl = buf.find('\n', from)) == std::string::npos) { from = buf.size(); if (!fetch(&from)) break; }
        std::string out = buf.substr(pos, nl == std::string::npos ? std::string::npos : nl - pos);
        pos = nl == std::string::npos ? buf.size() : nl + 1;
        if (nl == std::string::npos) { column += (long)StrBox(out).length(); return out; }
        ++line; column = 1;
        if (!out.empty() && out.back() == '\r') out.pop_back();
        return out;
    }
    std::string readAll() {                                          // "" for an empty file or at the end; VBScript has an error 62 there
        while (fetch()) { }
        std::string out = buf.substr(pos);
        advance(buf.size());
        return out;
    }
    std::string read(long long n) {
        if (n < 0) errBadCall();
        if (n == 0) return std::string();
        if (atEnd()) { pastEnd(); return std::string(); }
        size_t p = pos; long long k = 0;
        while (k < n) {
            if (p >= buf.size()) { size_t rel = p - pos; if (!fetch()) break; p = pos + rel; continue; }
            size_t st = u8Step((unsigned char)buf[p]);
            if (p + st > buf.size()) st = 1;
            k += st == 4 ? 2 : 1; p += st;
        }
        std::string out = buf.substr(pos, p - pos);
        advance(p);
        return out;
    }
    bool atEndOfLine() {
        if (atEnd()) return true;
        if (buf[pos] == '\n') return true;
        if (buf[pos] != '\r') return false;
        if (pos + 1 >= buf.size()) fetch();
        return pos + 1 < buf.size() && buf[pos + 1] == '\n';
    }
    // The members every readable stream shares. False: not one of them.
    bool member(Interpreter& in, const std::string& n, const std::string& name, Args& a, Value& out) {
        if (n == "readline")      { out = Value::str(readLine()); return true; }
        if (n == "readall")       { out = Value::str(readAll()); return true; }
        if (n == "read")          { out = Value::str(read(needInt(in, a, 0, name))); return true; }
        if (n == "skip" || n == "skipline") {
            const long long k = n == "skip" ? needInt(in, a, 0, name) : 1;
            if (k > 0 && atEnd()) raiseErr(62, "Input past end of file");
            if (n == "skip") read(k); else readLine();
            return true;
        }
        if (n == "atendofstream") { out = Value::boolean(atEnd()); return true; }
        if (n == "atendofline")   { out = Value::boolean(atEndOfLine()); return true; }
        if (n == "line")          { out = Value::integer((int32_t)line); return true; }
        if (n == "column")        { out = Value::integer((int32_t)column); return true; }
        return false;
    }
private:
    bool done = false;
    // Fetch once. Text already read is dropped now and then; `track` follows it.
    bool fetch(size_t* track = nullptr) {
        if (done) return false;
        if (pos > 65536) { buf.erase(0, pos); if (track) *track -= pos; pos = 0; }
        size_t before = buf.size();
        while (buf.size() == before) if (!more()) { done = !mayGrow(); return buf.size() != before; }
        return true;
    }
    void advance(size_t to) {
        for (; pos < to; ) {
            size_t st = u8Step((unsigned char)buf[pos]);
            if (pos + st > buf.size()) st = 1;
            if (buf[pos] == '\n') { ++line; column = 1; } else column += st == 4 ? 2 : 1;
            pos += st;
        }
    }
};
// The place in a text that is being written, for Line and Column.
struct WritePos {
    long line = 1, column = 1;
    void add(const std::string& s) { for (char c : s) { if (c == '\n') { ++line; column = 1; } else if (((unsigned char)c & 0xC0) != 0x80) ++column; } }
};
struct StdinSource : TextSource { bool more() override { return stdinRead(buf); } };
static TextSource& stdinSource() { static StdinSource s; return s; }

// Amber.StdIn / StdOut / StdErr.
struct StdStream : IObject {
    int which;                                                       // 0 in, 1 out, 2 err
    static WritePos& at(int w) { static WritePos p[3]; return p[w]; }        // of what was written through these objects
    void put(const std::string& s) { outWrite(which, s); at(which).add(s); }
    explicit StdStream(int w) : which(w) {}
    std::string typeName() const override { return "TextStream"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        Value out;
        limitArgs(a, n, name, "");
        if (n == "close" || n == "flush") return out;                 // it goes out at once anyway
        if (which == 0) { if (stdinSource().member(in, n, name, a, out)) return out; }
        else {
            if (n == "write")           { need(a, 0, name); put(streamText(in, a)); return out; }
            if (n == "writeline")       { put(streamText(in, a) + kEol); return out; }
            if (n == "writeblanklines") { long long k = needInt(in, a, 0, name); if (k < 0) errBadCall(); for (; k > 0; --k) put(kEol); return out; }
            if (n == "line")            return Value::integer((int32_t)at(which).line);
            if (n == "column")          return Value::integer((int32_t)at(which).column);
        }
        if (n.rfind("write", 0) == 0 || n.rfind("read", 0) == 0 || n.rfind("skip", 0) == 0 || n.rfind("atend", 0) == 0) raiseErr(54, "Bad file mode");
        errMember(name);
    }
};

// ------------------------------------------------------------ Shell
struct PipeSource : TextSource {                                     // output of a child process
    std::shared_ptr<ChildProcess> child; int which; std::string raw;
    PipeSource(std::shared_ptr<ChildProcess> c, int w) : child(std::move(c)), which(w) {}
    bool quietEnd() const override { return true; }
    bool more() override {
        std::string got;
        bool ok = child->read(which, got);
        raw += got;
        // Convert whole lines only, so no character is ever cut in half.
        size_t cut = ok ? raw.rfind('\n') : raw.size();
        if (ok && cut == std::string::npos) { if (raw.size() < 4 || !isPlainAscii(raw.data(), raw.size())) return true; cut = raw.size(); }
        else if (ok) ++cut;
        buf += childText(raw.substr(0, cut));
        raw.erase(0, cut);
        return ok;
    }
};
struct PipeStream : IObject {
    std::shared_ptr<ChildProcess> child; int which; PipeSource src;
    WritePos at; bool open = true;
    PipeStream(const std::shared_ptr<ChildProcess>& c, int w) : child(c), which(w), src(c, w) {}
    std::string typeName() const override { return "TextStream"; }
    void put(const std::string& s) { child->write(childBytes(s)); at.add(s); }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        Value out;
        limitArgs(a, n, name, "");
        if (n == "close") { open = false; if (which == 0) child->closeInput(); return out; }
        if (!open) raiseErr(91, "Object variable not set");
        if (which == 0) {
            if (n == "write")           { need(a, 0, name); put(streamText(in, a)); return out; }
            if (n == "writeline")       { put(streamText(in, a) + kEol); return out; }
            if (n == "writeblanklines") { long long k = needInt(in, a, 0, name); if (k < 0) errBadCall(); for (; k > 0; --k) put(kEol); return out; }
            if (n == "line")            return Value::integer((int32_t)at.line);
            if (n == "column")          return Value::integer((int32_t)at.column);
            if (n.rfind("read", 0) == 0) raiseErr(54, "Bad file mode");
        } else {
            if (src.member(in, n, name, a, out)) return out;
            if (n.rfind("write", 0) == 0) raiseErr(54, "Bad file mode");
        }
        errMember(name);
    }
};
struct ExecObject : IObject {
    std::shared_ptr<ChildProcess> child;
    ObjectPtr io[3];
    explicit ExecObject(std::shared_ptr<ChildProcess> c) : child(std::move(c)) {
        for (int k = 0; k < 3; ++k) io[k] = std::make_shared<PipeStream>(child, k);
    }
    std::string typeName() const override { return "WshExec"; }
    Value get(Interpreter&, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "stdin")     return Value::object(io[0]);
        if (n == "stdout")    return Value::object(io[1]);
        if (n == "stderr")    return Value::object(io[2]);
        if (n == "status")    return Value::integer(child->running() ? 0 : 1);
        if (n == "exitcode")  return Value::integer(child->running() ? 0 : child->exitCode());
        if (n == "processid") return Value::integer((int32_t)child->id());
        if (n == "terminate") { child->terminate(); return Value::empty(); }
        errMember(name);
    }
};
// What the shell writes to the environment or the registry for True and False: -1 and 0.
static std::string shellText(const Value& v) { return v.type == Value::Type::Bool ? (v.b ? "-1" : "0") : notNull(v).toStr(); }
// Shell.Environment("PROCESS" | "USER" | "SYSTEM" | "VOLATILE")
struct EnvObject : IObject {
    std::string scope;
    explicit EnvObject(std::string s) : scope(std::move(s)) {}
    std::string typeName() const override { return "IWshEnvironment"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n.empty() || n == "item") { std::string v; envGet(scope, needStr(in, a, 0, ""), v); return Value::str(v); }
        if (n == "count" || n == "length") return Value::count(envAll(scope).size());
        if (n == "remove") { envSet(scope, needStr(in, a, 0, name), nullptr); return Value::empty(); }
        errMember(name);
    }
    void set(Interpreter& in, const std::string& name, Args& a, const Value& val, bool) override {
        std::string n = toLower(name);
        if (!n.empty() && n != "item") errMember(name);
        const std::string v = shellText(val);
        envSet(scope, needStr(in, a, 0, name), &v);
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& s : envAll(scope)) if (!each(Value::str(s))) break;
        return true;
    }
};
static std::string expandEnv(const std::string& s) {                 // unknown %names% stay as they are
    std::string out;
    for (size_t i = 0; i < s.size(); ) {
        size_t e = s[i] == '%' ? s.find('%', i + 1) : std::string::npos;
        std::string v;
        if (e != std::string::npos && e > i + 1 && envGet("process", s.substr(i + 1, e - i - 1), v)) { out += v; i = e + 1; }
        else out += s[i++];
    }
    return out;
}
static void setCurrentFolder(const std::string& p);                  // or raises the system's own error
struct SpecialFoldersObject : IObject {
    std::string typeName() const override { return "IWshCollection"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        std::vector<std::string> all = specialFolderNames();
        if (n == "count" || n == "length") return Value::count(all.size());
        if (!n.empty() && n != "item") errMember(name);
        const Value& k = need(a, 0, name);
        if (k.isString()) return Value::str(specialFolder(k.s()));
        long long i = in.valueOf(k).toI64();
        if (i < 0 || i >= (long long)all.size()) raiseErr(9, "Subscript out of range");
        return Value::str(specialFolder(all[(size_t)i]));
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& s : specialFolderNames()) if (!each(Value::str(specialFolder(s)))) break;
        return true;
    }
};
// Native replacement for WScript.Shell; no COM involved.
struct ShellObject : IObject {
    std::string typeName() const override { return "IWshShell3"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "run3 popup4 regwrite3 logevent3");
        if (n == "run") {
            std::string cmd = expandEnv(needStr(in, a, 0, name));
            const Value code = Value::integer(processRun(cmd, (int)optInt(in, a, 1, 1), a.has(1), optBool(in, a, 2, false)));
            in.waited();
            return code;
        }
        if (n == "exec") return Value::object(std::make_shared<ExecObject>(processStart(expandEnv(needStr(in, a, 0, name)))));
        if (n == "environment") {
            // Without a scope it means the machine's own variables, as in WSH.
            auto env = std::make_shared<EnvObject>(a.has(0) ? toLower(in.textOf(a[0])) : std::string("system"));
            const std::string& s = env->scope;
            if (s != "process" && s != "user" && s != "system" && s != "volatile") errBadCall();
            return Value::object(env);
        }
        if (n == "expandenvironmentstrings") return Value::str(expandEnv(needStr(in, a, 0, name)));
        if (n == "currentdirectory") return Value::str(P8(fs::current_path()));
        if (n == "popup") {
            double secs = a.has(1) ? in.valueOf(a[1]).toDouble() : 0.0;
            return Value::integer((int32_t)ui::msgBox(needStr(in, a, 0, name), (long)optInt(in, a, 3, 0), optStr(in, a, 2), secs));
        }
        if (n == "regread")   return regRead(needStr(in, a, 0, name));
        if (n == "regwrite") {
            Value v = need(a, 1, name);
            if (v.isObject()) v = v.ref ? plain(in, v) : Value::null();                             // Nothing fits nowhere, like Null
            regWrite(needStr(in, a, 0, name), v, optStr(in, a, 2));
            return Value::empty();
        }
        if (n == "regdelete") { regDelete(needStr(in, a, 0, name)); return Value::empty(); }
        if (n == "specialfolders") {
            auto sf = std::make_shared<SpecialFoldersObject>();
            return a.empty() ? Value::object(sf) : sf->get(in, "", a);
        }
        if (n == "createshortcut") return Value::object(makeShortcut(needStr(in, a, 0, name)));
        if (n == "appactivate")    return Value::boolean(appActivate(in.valueOf(need(a, 0, name))));
        if (n == "sendkeys")       { sendKeys(needStr(in, a, 0, name)); return Value::empty(); }
        if (n == "logevent")       return Value::boolean(logEvent((int)needInt(in, a, 0, name), optStr(in, a, 1)));
        errMember(name);
    }
    void set(Interpreter&, const std::string& name, Args&, const Value& val, bool) override {
        if (toLower(name) != "currentdirectory") errMember(name);
        setCurrentFolder(osPath(notNull(val).toStr()));
    }
};

// ------------------------------------------------------------ host object
// Amber.Arguments, and its Named (/name:value) and Unnamed parts.
struct ArgumentsObject : IObject {
    std::vector<std::string> items;
    explicit ArgumentsObject(std::vector<std::string> a) : items(std::move(a)) {}
    std::string typeName() const override { return "Object"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    static bool isNamed(const std::string& s) { return s.size() > 1 && s[0] == '/'; }
    Value get(Interpreter& in, const std::string& name, Args& a) override;
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& s : items) if (!each(Value::str(s))) break;
        return true;
    }
};
struct NamedArguments : IObject {
    std::vector<std::pair<std::string, Value>> items;
    explicit NamedArguments(const std::vector<std::string>& a) {
        for (auto& s : a) {
            if (!ArgumentsObject::isNamed(s)) continue;
            size_t c = s.find(':');
            std::string key = s.substr(1, c == std::string::npos ? std::string::npos : c - 1);
            // /flag+ and /flag- are switches, /name alone has no value.
            Value v;
            if (c != std::string::npos) v = Value::str(s.substr(c + 1));
            else if (key.size() > 1 && (key.back() == '+' || key.back() == '-')) { v = Value::boolean(key.back() == '+'); key.pop_back(); }
            items.push_back({key, v});
        }
    }
    std::string typeName() const override { return "Object"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    const Value* find(const std::string& key) const {
        std::string k = toLower(key);
        for (auto& p : items) if (toLower(p.first) == k) return &p.second;
        return nullptr;
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "count" || n == "length") return Value::count(items.size());
        if (n == "exists") return Value::boolean(find(needStr(in, a, 0, name)) != nullptr);
        if (n.empty() || n == "item") { const Value* v = find(needStr(in, a, 0, name)); return v ? *v : Value::empty(); }
        errMember(name);
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& p : items) if (!each(Value::str(p.first))) break;
        return true;
    }
};
Value ArgumentsObject::get(Interpreter& in, const std::string& name, Args& a) {
    std::string n = toLower(name);
    limitArgs(a, n, name, "");
    if (n == "count" || n == "length") return Value::count(items.size());
    if (n.empty() || n == "item") {
        long long i = needInt(in, a, 0, name);
        if (i < 0 || i >= (long long)items.size()) raiseErr(9, "Subscript out of range");
        return Value::str(items[(size_t)i]);
    }
    if (n == "named" || n == "unnamed") {
        ObjectPtr part;
        if (n == "named") part = std::make_shared<NamedArguments>(items);
        else {
            std::vector<std::string> rest;
            for (auto& s : items) if (!isNamed(s)) rest.push_back(s);
            part = std::make_shared<ArgumentsObject>(rest);
        }
        return a.empty() ? Value::object(part) : part->get(in, "", a);
    }
    errMember(name);
}

static Value createComObject(const std::string& progid, const std::string& server);   // raises 429 when it cannot
static Value getComObject(const std::string& path, bool hasPath, const std::string& progid);
static void connectEvents(const Value& v, const std::string& prefix, const std::string& progid);
static void disconnectEvents(const Value* v);

struct AmberObject : IObject {
    std::string scriptName, scriptFullName, scriptPath;
    std::vector<std::string> scriptArgs;
    ObjectPtr streams[3];
    bool interactive = true;
    long timeout = 0;                                                // seconds; 0 is no limit
    std::string typeName() const override { return "Amber"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        if (n == "echo") {
            std::string out;
            for (size_t k = 0; k < a.size(); ++k) {
                if (k) out += ' ';
                if (!a.has(k)) continue;
                const Value v = in.valueOf(a[k]);
                out += v.isNull() ? "null" : v.toStr();              // WScript.Echo has -1 for True
            }
            if (interactive) ui::echo(out);
            return Value::empty();
        }
        limitArgs(a, n, name, "createobject2 connectobject2 getobject3");
        if (n == "arguments" || n == "args") {
            auto ao = std::make_shared<ArgumentsObject>(scriptArgs);
            return a.empty() ? Value::object(ao) : ao->get(in, "", a);
        }
        if (n == "stdin" || n == "stdout" || n == "stderr") {
            int w = n == "stdin" ? 0 : n == "stdout" ? 1 : 2;
            if (!streams[w]) streams[w] = std::make_shared<StdStream>(w);
            return Value::object(streams[w]);
        }
        if (n == "sleep")          { sleepMs(needInt(in, a, 0, name)); in.waited(); return Value::empty(); }
        if (n == "quit")           in.quit((int)optInt(in, a, 0, 0));
        // FullName, Path and Name describe the interpreter; Script* the script.
        if (n == "fullname")       return Value::str(g_hostExe);
        if (n == "path")           return Value::str(path::parent(g_hostExe));
        if (n == "name")           return Value::str("Amber Script Host");
        if (n == "version")        return Value::str(AMBER_VERSION_TEXT);
        if (n == "buildversion")   return Value::integer(AMBER_VERSION_BUILD);
        if (n == "scriptname")     return Value::str(scriptName);
        if (n == "scriptfullname") return Value::str(scriptFullName);
        if (n == "scriptpath" || n == "scriptdir") return Value::str(scriptPath);
        if (n == "interactive")    return Value::boolean(interactive);
        if (n == "timeout")        return Value::integer((int32_t)timeout);
        if (n == "createobject") {
            const std::string id = needStr(in, a, 0, name), prefix = optStr(in, a, 1);
            Value v = createComObject(id, std::string());
            if (!prefix.empty()) connectEvents(v, prefix, id);
            return v;
        }
        if (n == "connectobject")    { connectEvents(need(a, 0, name), needStr(in, a, 1, name), std::string()); return Value::empty(); }
        if (n == "disconnectobject") { disconnectEvents(&need(a, 0, name)); return Value::empty(); }
        if (n == "getobject") {
            if (a.empty()) errArgCount(name);
            Value v = getComObject(optStr(in, a, 0), a.has(0), optStr(in, a, 1));
            if (a.has(2) && !optStr(in, a, 2).empty()) connectEvents(v, optStr(in, a, 2), optStr(in, a, 1));
            return v;
        }
        errMember(name);
    }
    void set(Interpreter& in, const std::string& name, Args&, const Value& val, bool) override {
        std::string n = toLower(name);
        if (n == "interactive")  interactive = val.toBool();
        else if (n == "timeout") {
            const long t = val.toLong();
            if (t < 0) errBadCall();
            timeout = t; in.deadline = t > 0 ? nowTick() + (double)t : 0;
        } else errReadOnly(name);
    }
    bool tryDefault(Interpreter&, Value& out) override { out = Value::str("Amber Script Host"); return true; }
};
void Interpreter::checkDeadline() {
    if (nowTick() < deadline) return;
    deadline = 0;
    ui::error("Script execution time was exceeded on script \"" + host->scriptFullName + "\".\nScript execution was terminated.");
    quit(1);
}

// ------------------------------------------------------------ List
struct ListObject : IObject {
    ~ListObject() override { disposeValues(data); }
    std::vector<Value> data;
    std::string typeName() const override { return "List"; }
    bool takesObjects() const override { return true; }
    static bool eq(const Value& a, const Value& b) {
        if (a.isObject() || b.isObject()) return a.isObject() && b.isObject() && a.ref == b.ref;
        if (a.isArray() || b.isArray() || a.isNull() || b.isNull()) return a.type == b.type && a.ref == b.ref;
        if (a.isEmpty() || b.isEmpty()) return a.isEmpty() && b.isEmpty();
        return ops::compareLoose(a, b) == 0;
    }
    // A total order for Sort: Empty and Null first, then numbers (numeric text
    // included) by value, then text, then everything that has no order.
    struct Key { int rank; double num; const Value* v; };
    static Key keyOf(const Value& v) {
        double x;
        if (v.isEmpty() || v.isNull()) return {0, 0, &v};
        if (v.isString()) return parseNumber(v.s(), x) == 0 ? Key{1, x, &v} : Key{2, 0, &v};
        if (v.isObject() || v.isArray() || v.isMissing()) return {3, 0, &v};
        return {1, v.toDouble(), &v};
    }
    static bool less(const Key& a, const Key& b) {
        if (a.rank != b.rank) return a.rank < b.rank;
        if (a.rank == 1) return a.num < b.num;
        if (a.rank == 2) return a.v->s() < b.v->s();
        return false;
    }
    size_t index(long long i, bool end = false) const {
        if (i < 0 || i >= (long long)data.size() + (end ? 1 : 0)) raiseErr(9, "Subscript out of range");
        return (size_t)i;
    }
    long long find(const Value& v) const {
        for (size_t k = 0; k < data.size(); ++k) if (eq(data[k], v)) return (long long)k;
        return -1;
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        if (n.empty() || n == "item") {
            if (a.size() > 1) errArgCount(name);
            return data[index(needInt(in, a, 0, name))];
        }
        if (n == "count")    return Value::count(data.size());
        if (n == "add" || n == "append" || n == "push") {
            if (a.empty()) errArgCount(name);
            for (auto& v : a) { data.push_back(v); data.back().fixed = false; }
            return Value::empty();
        }
        if (n == "insert")   { size_t k = index(needInt(in, a, 0, name), true); data.insert(data.begin() + (std::ptrdiff_t)k, need(a, 1, name)); return Value::empty(); }
        if (n == "removeat") { size_t k = index(needInt(in, a, 0, name)); Value dead = std::move(data[k]); data.erase(data.begin() + (std::ptrdiff_t)k); return Value::empty(); }
        if (n == "remove") {
            long long k = find(need(a, 0, name));
            if (k < 0) return Value::boolean(false);
            Value dead = std::move(data[(size_t)k]);
            data.erase(data.begin() + (std::ptrdiff_t)k);
            return Value::boolean(true);
        }
        if (n == "clear")    { std::vector<Value> dead; dead.swap(data); return Value::empty(); }
        if (n == "contains") return Value::boolean(find(need(a, 0, name)) >= 0);
        if (n == "indexof")  return Value::integer((int32_t)find(need(a, 0, name)));
        if (n == "swap")     { size_t i = index(needInt(in, a, 0, name)), j = index(needInt(in, a, 1, name)); std::swap(data[i], data[j]); return Value::empty(); }
        if (n == "reverse")  { std::reverse(data.begin(), data.end()); return Value::empty(); }
        if (n == "sort") {
            std::vector<Key> k; k.reserve(data.size());
            for (auto& v : data) k.push_back(keyOf(v));
            std::stable_sort(k.begin(), k.end(), less);
            std::vector<Value> r; r.reserve(data.size());
            for (auto& q : k) r.push_back(*q.v);
            data.swap(r);
            return Value::empty();
        }
        if (n == "first" || n == "last") { if (data.empty()) raiseErr(9, "Subscript out of range"); return n == "first" ? data.front() : data.back(); }
        if (n == "toarray")  return makeArray(data);
        errMember(name);
    }
    Value* slot(Interpreter& in, const std::string& n, Args& a) override {
        return a.size() == 1 && (n.empty() || n == "item") ? &data[index(needInt(in, a, 0, n))] : nullptr;
    }
    void set(Interpreter& in, const std::string& name, Args& a, const Value& val, bool isSet) override {
        std::string n = toLower(name);
        if (!n.empty() && n != "item") errReadOnly(name);
        const Value v = isSet ? val : in.letValue(val);
        Value& d = data[index(needInt(in, a, 0, name))];
        Value old = std::move(d);
        storeValue(d, v);
    }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (size_t k = 0; k < data.size(); ++k) { Value v = data[k]; if (!each(v)) break; }
        return true;
    }
};

// ------------------------------------------------------------ Dictionary
// Keys are typed: the number 1 and the text "1" differ, 1 and 1.0 do not, and
// objects are compared by identity. Items keep the order they were added in.
static std::string foldCase(const std::string& t, bool up);
struct DictionaryObject : IObject {
    struct Entry { Value key, item; bool live = true; };
    ~DictionaryObject() override {
        std::vector<Value> v; v.reserve(entries.size());
        for (Entry& e : entries) if (e.item.isObject() || e.item.isArray()) v.push_back(std::move(e.item));
        disposeValues(v);
    }
    std::vector<Entry> entries;
    std::unordered_map<std::string, size_t> index;
    int32_t compareMode = 0;                                           // 0 = exact, anything else ignores case
    int walking = 0;                                                   // For Each loops running over the entries
    static constexpr size_t npos = (size_t)-1;
    std::string typeName() const override { return "Dictionary"; }
    bool takesObjects() const override { return true; }

    std::string keyOf(const Value& v) const {
        switch (v.type) {
            case Value::Type::String: return "s" + (compareMode == 0 ? v.s() : foldCase(v.s(), false));
            case Value::Type::Null:   return "z";
            case Value::Type::Empty:  return "e";
            case Value::Type::Object: { char b[32]; std::snprintf(b, sizeof b, "o%p", (void*)v.obj()); return b; }
            case Value::Type::Array:
            case Value::Type::Missing: errBadCall();
            case Value::Type::Bool: case Value::Type::Int: case Value::Type::Int64:
                return "n" + std::to_string(v.toI64());
            default: {
                double d = v.toDouble();
                if (std::floor(d) == d && std::fabs(d) < 9.0e18) return "n" + std::to_string((long long)d);
                char b[40]; std::snprintf(b, sizeof b, "n%.17g", d); return b;
            }
        }
    }
    // Empty is the same key as 0 and as "", although those two differ from each other.
    size_t find(const Value& k, std::string& id) const {
        auto at = [&](const std::string& s) { auto it = index.find(s); return it == index.end() ? npos : it->second; };
        id = keyOf(k);
        size_t r = at(id);
        if (k.type == Value::Type::Empty) r = std::min(r, std::min(at("n0"), at("s")));
        else if (r == npos && (id == "n0" || id == "s")) r = at("e");
        return r;
    }
    size_t find(const Value& k) const { std::string id; return find(k, id); }
    size_t put(const Value& k, const std::string& id) {
        size_t at = entries.size();
        entries.push_back(Entry());
        storeValue(entries.back().key, k);
        index[id] = at;
        return at;
    }
    void compact() {
        if (walking || entries.size() < 64 || entries.size() < 2 * index.size()) return;
        size_t w = 0;
        for (size_t r = 0; r < entries.size(); ++r) if (entries[r].live) { if (w != r) entries[w] = std::move(entries[r]); index[keyOf(entries[w].key)] = w; ++w; }
        entries.resize(w);
    }
    std::vector<Value> collect(bool items) const {
        std::vector<Value> v; v.reserve(index.size());
        for (auto& e : entries) if (e.live) v.push_back(items ? e.item : e.key);
        return v;
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "add2 keys9 items9");
        if (n.empty() || n == "item") {
            const Value& k = need(a, 0, name);
            std::string id;
            size_t at = find(k, id);
            if (at == npos) at = put(k, id);                           // reading a missing key adds it, as in VBScript
            return entries[at].item;
        }
        if (n == "exists") return Value::boolean(find(need(a, 0, name)) != npos);
        if (n == "count")  return Value::count(index.size());
        if (n == "add") {
            const Value& k = need(a, 0, name); const Value& v = need(a, 1, name);
            std::string id;
            if (find(k, id) != npos) raiseErr(457, "This key is already associated with an element of this collection");
            storeValue(entries[put(k, id)].item, v);
            return Value::empty();
        }
        if (n == "keys" || n == "items") {
            Value arr = makeArray(collect(n == "items"));
            return a.empty() ? arr : in.indexValue(arr, a, name);
        }
        if (n == "remove") {
            size_t at = find(need(a, 0, name));
            if (at == npos) raiseErr(32811, "Element not found");
            index.erase(keyOf(entries[at].key));
            Entry dead = std::move(entries[at]);
            entries[at] = Entry(); entries[at].live = false;
            compact();
            return Value::empty();
        }
        if (n == "removeall") { std::vector<Entry> dead; dead.swap(entries); index.clear(); return Value::empty(); }
        if (n == "comparemode") return Value::integer(compareMode);
        errMember(name);
    }
    Value* slot(Interpreter&, const std::string& n, Args& a) override {
        const size_t at = a.size() == 1 && (n.empty() || n == "item") ? find(a[0]) : npos;
        return at == npos ? nullptr : &entries[at].item;
    }
    void set(Interpreter& in, const std::string& name, Args& a, const Value& val, bool isSet) override {
        std::string n = toLower(name);
        if (isSet && !n.empty() && n != "item") errMember(name);
        const Value v = isSet ? val : in.letValue(val);
        if (n.empty() || n == "item") {
            const Value& k = need(a, 0, name);
            std::string id;
            size_t at = find(k, id);
            if (at == npos) at = put(k, id);
            Value& d = entries[at].item;
            Value old = std::move(d);
            storeValue(d, v);
            return;
        }
        if (n == "key") {                                              // rename a key, keeping its item and place
            size_t at = find(need(a, 0, name));
            if (at == npos) raiseErr(32811, "Element not found");
            std::string to;
            size_t other = find(v, to);
            if (other != npos && other != at) raiseErr(457, "This key is already associated with an element of this collection");
            index.erase(keyOf(entries[at].key)); index[to] = at;
            storeValue(entries[at].key, v);
            return;
        }
        if (n == "comparemode") {
            long long m = in.valueOf(v).toI64();
            if (m < INT32_MIN || m > INT32_MAX) errOverflow();
            if (!index.empty()) errBadCall();
            compareMode = (int32_t)m;
            return;
        }
        errReadOnly(name);
    }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs a key
    // A walk over the live entries: a key added on the way is visited, a removed one is not.
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        struct Walk { int& n; explicit Walk(int& c) : n(c) { ++n; } ~Walk() { --n; } } walk(walking);
        for (size_t i = 0; i < entries.size(); ++i) {
            if (!entries[i].live) continue;
            Value k = entries[i].key;
            if (!each(k)) break;
        }
        return true;
    }
};

// ------------------------------------------------------------ RegExp
// VBScript 5.5 regular expressions over UTF-16 units: greedy and lazy
// quantifiers, groups, back-references, look-ahead. The matcher backtracks on
// a stack of its own, so a long text can never overflow the program's stack.
static unsigned long foldCp(unsigned long cp, bool up);
class Regex {
public:
    std::u16string pat;
    bool icase = false, multiline = false;
    int groups = 0;                                                  // capturing groups

    void compile(const std::string& pattern, bool ignoreCase, bool multi) {
        pat = toUtf16(pattern); icase = ignoreCase; multiline = multi;
        p = 0; groups = 0; loops = 0; code.clear(); sets.clear(); nodes.clear();
        int root = parseAlt();
        if (p < pat.size()) bad(5017);                               // a ) without its (
        emit(root);
        code.push_back(Ins(Match));
        first = -1;
        if (!code.empty() && code[0].op == Char && !icase) first = code[0].ch;
    }
    // Find the leftmost match at or after `from`. cap[2k], cap[2k+1] delimit
    // group k, or are -1 when it took no part.
    bool search(const std::u16string& text, size_t from, std::vector<int>& cap) {
        s = text.data(); n = (int)text.size();
        cap.assign((size_t)(groups + 1) * 2, -1);
        regs.assign((size_t)(loops * 2 + groups + 1), 0);          // two per loop, then where each open group began
        for (int i = (int)from; i <= n; ++i) {
            if (first >= 0) {
                while (i < n && s[i] != (char16_t)first) ++i;
                if (i >= n) return false;
            }
            caps = &cap; steps = 0; stack.clear();
            int end = -1;
            if (run(0, i, end)) { cap[0] = i; cap[1] = end; return true; }
        }
        return false;
    }
private:
    enum Code : unsigned char { Char, Any, Set, Bol, Eol, WordB, NWordB, Open, Close, Split, Jmp, Back, Look, LookEnd, Run, LoopInit, LoopTest, LoopEnter, LoopNext, Match };
    struct Ins { Code op; Code unit = Any; bool greedy = true, neg = false; char16_t ch = 0; int x = 0, y = 0, lo = 0, hi = -1; explicit Ins(Code c) : op(c) {} };
    struct CharSet {
        bool neg = false;
        std::vector<std::pair<int, int>> r;
        bool raw(int c) const { for (auto& q : r) if (c >= q.first && c <= q.second) return true; return false; }
    };
    struct Node {
        enum K { Empty, Unit, Bol, Eol, WordB, NWordB, Group, Look, Back, Cat, Alt, Repeat } k = Empty;
        Code unit = Any; char16_t ch = 0; int idx = 0; bool neg = false, greedy = true; int lo = 0, hi = -1;
        std::vector<int> kids;
    };
    struct Entry { int kind, a, b, c; };                             // 0 restore, 1 alternative, 2 greedy run, 3 lazy run
    std::vector<Ins> code; std::vector<CharSet> sets; std::vector<Node> nodes;
    size_t p = 0; int loops = 0, first = -1;
    const char16_t* s = nullptr; int n = 0;
    std::vector<int>* caps = nullptr; std::vector<int> regs; std::vector<Entry> stack;
    long steps = 0;

    [[noreturn]] static void bad(long num) { raiseErr(num, standardError(num)); }
    int add(const Node& x) { nodes.push_back(x); return (int)nodes.size() - 1; }
    int parseAlt() {
        stackCheck();
        Node alt; alt.k = Node::Alt;
        while (true) {
            Node cat; cat.k = Node::Cat;
            while (p < pat.size() && pat[p] != '|' && pat[p] != ')') cat.kids.push_back(parseTerm());
            alt.kids.push_back(cat.kids.size() == 1 ? cat.kids[0] : add(cat));
            if (p < pat.size() && pat[p] == '|') { ++p; continue; }
            return alt.kids.size() == 1 ? alt.kids[0] : add(alt);
        }
    }
    bool quantifier(int& lo, int& hi) {
        if (p >= pat.size()) return false;
        char16_t c = pat[p];
        if (c == '*') { lo = 0; hi = -1; ++p; return true; }
        if (c == '+') { lo = 1; hi = -1; ++p; return true; }
        if (c == '?') { lo = 0; hi = 1; ++p; return true; }
        if (c != '{') return false;
        size_t q = p + 1; long a = 0, b = 0; size_t d = q;
        while (q < pat.size() && pat[q] >= '0' && pat[q] <= '9') { a = std::min(a * 10 + (pat[q] - '0'), 1000000L); ++q; }
        if (q == d) return false;
        bool comma = q < pat.size() && pat[q] == ',', open = false;
        if (comma) {
            size_t e = ++q;
            while (q < pat.size() && pat[q] >= '0' && pat[q] <= '9') { b = std::min(b * 10 + (pat[q] - '0'), 1000000L); ++q; }
            open = q == e;
        } else b = a;
        if (q >= pat.size() || pat[q] != '}') return false;
        if (!open && b < a) bad(5017);
        p = q + 1; lo = (int)a; hi = open ? -1 : (int)b;
        return true;
    }
    int parseTerm() {
        int lo, hi;
        if (quantifier(lo, hi)) bad(5018);
        int atom = parseAtom();
        if (!quantifier(lo, hi)) return atom;
        Node r; r.k = Node::Repeat; r.lo = lo; r.hi = hi; r.kids.push_back(atom);
        if (p < pat.size() && pat[p] == '?') { r.greedy = false; ++p; }
        int a, b; size_t save = p;
        if (quantifier(a, b)) { p = save; bad(5018); }
        return add(r);
    }
    int unit(Code c, char16_t ch, int set) { Node u; u.k = Node::Unit; u.unit = c; u.ch = ch; u.idx = set; return add(u); }
    int addSet(CharSet cs) { sets.push_back(std::move(cs)); return (int)sets.size() - 1; }
    static void classRanges(char16_t c, std::vector<std::pair<int, int>>& out) {
        std::vector<std::pair<int, int>> r;
        switch (c | 0x20) {
            case 'd': r = {{'0','9'}}; break;
            case 's': r = {{9,13},{32,32}}; break;
            default:  r = {{'0','9'},{'A','Z'},{'_','_'},{'a','z'},{0x130,0x130}}; break;      // see plainChar
        }
        if (c & 0x20) { out.insert(out.end(), r.begin(), r.end()); return; }
        int at = 0;                                                  // \D \S \W : the complement
        for (auto& q : r) { if (q.first > at) out.push_back({at, q.first - 1}); at = q.second + 1; }
        out.push_back({at, 0xFFFF});
    }
    static int hexVal(char16_t c) { return c >= '0' && c <= '9' ? c - '0' : (c | 0x20) >= 'a' && (c | 0x20) <= 'f' ? (c | 0x20) - 'a' + 10 : -1; }
    // The character meant by an escape; p is just past the backslash. Returns -1
    // for a class such as \d and leaves p on its letter.
    int escapeChar(bool inClass) {
        if (p >= pat.size()) bad(5017);
        char16_t c = pat[p++];
        switch (c) {
            case 'd': case 'D': case 's': case 'S': case 'w': case 'W': --p; return -1;
            case 'n': return '\n';  case 'r': return '\r';  case 't': return '\t';
            case 'f': return '\f';  case 'v': return '\v';
            case 'b': if (inClass) return '\b'; return 'b';
            case 'c':
                if (p < pat.size() && ((pat[p] | 0x20) >= 'a' && (pat[p] | 0x20) <= 'z')) return pat[p++] & 31;
                return 'c';
            case 'x': case 'u': {
                size_t want = c == 'x' ? 2 : 4; int v = 0;
                if (p + want > pat.size()) return c;
                for (size_t k = 0; k < want; ++k) { int h = hexVal(pat[p + k]); if (h < 0) return c; v = v * 16 + h; }
                p += want;
                return v;
            }
            default: break;
        }
        if (c >= '0' && c <= '7') {                                  // octal, up to \377
            int v = c - '0';
            for (int k = 0; k < 2 && p < pat.size() && pat[p] >= '0' && pat[p] <= '7' && v * 8 + (pat[p] - '0') <= 255; ++k) v = v * 8 + (pat[p++] - '0');
            return v;
        }
        return c;
    }
    int parseAtom() {
        char16_t c = pat[p++];
        Node x;
        switch (c) {
            case '.': return unit(Any, 0, 0);
            case '^': x.k = Node::Bol; return add(x);
            case '$': x.k = Node::Eol; return add(x);
            case '[': return parseClass();
            case '(': {
                if (p < pat.size() && pat[p] == '?') {
                    char16_t k = p + 1 < pat.size() ? pat[p + 1] : 0;
                    if (k != ':' && k != '=' && k != '!') bad(5017);
                    p += 2;
                    int in = parseAlt();
                    if (p >= pat.size()) bad(5020);
                    ++p;
                    if (k == ':') return in;
                    x.k = Node::Look; x.neg = k == '!'; x.kids.push_back(in);
                    return add(x);
                }
                x.k = Node::Group; x.idx = ++groups;
                x.kids.push_back(parseAlt());
                if (p >= pat.size()) bad(5020);
                ++p;
                return add(x);
            }
            case '\\': {
                if (p >= pat.size()) bad(5017);
                char16_t e = pat[p];
                if (e == 'b' || e == 'B') { ++p; x.k = e == 'b' ? Node::WordB : Node::NWordB; return add(x); }
                if (e >= '1' && e <= '9') {                          // a back-reference if that many groups came before it
                    size_t q = p; int v = 0;
                    while (q < pat.size() && pat[q] >= '0' && pat[q] <= '9' && v * 10 + (pat[q] - '0') <= groups) v = v * 10 + (pat[q++] - '0');
                    if (v > 0) { p = q; x.k = Node::Back; x.idx = v; return add(x); }
                }
                int v = escapeChar(false);
                if (v >= 0) return unit(Char, (char16_t)v, 0);
                CharSet cs; classRanges(pat[p++], cs.r);
                return unit(Set, 0, addSet(cs));
            }
            default: return unit(Char, c, 0);
        }
    }
    int parseClass() {
        CharSet cs;
        if (p < pat.size() && pat[p] == '^') { cs.neg = true; ++p; }
        const size_t start = p;                                      // a ] in first place is an ordinary character
        while (true) {
            if (p >= pat.size()) bad(5019);
            if (pat[p] == ']' && p > start) { ++p; break; }
            int a = classChar(cs);
            if (a >= 0 && p + 1 < pat.size() && pat[p] == '-' && pat[p + 1] != ']') {
                ++p;
                int b = classChar(cs);
                if (b < 0) { cs.r.push_back({a, a}); cs.r.push_back({'-', '-'}); continue; }
                if (b < a) bad(5021);
                cs.r.push_back({a, b});
            } else if (a >= 0) cs.r.push_back({a, a});
        }
        return unit(Set, 0, addSet(cs));
    }
    int classChar(CharSet& cs) {                                     // -1: a class such as \d, already added
        char16_t c = pat[p++];
        if (c != '\\') return c;
        int v = escapeChar(true);
        if (v < 0) classRanges(pat[p++], cs.r);
        return v;
    }
    void emit(int id) {
        stackCheck();
        if (code.size() > 2000000) bad(5017);
        const Node x = nodes[(size_t)id];
        switch (x.k) {
            case Node::Empty: break;
            case Node::Unit: { Ins i(x.unit); i.ch = icase ? plainChar(x.ch) : x.ch; i.x = x.idx; code.push_back(i); break; }
            case Node::Bol:    code.push_back(Ins(Bol)); break;
            case Node::Eol:    code.push_back(Ins(Eol)); break;
            case Node::WordB:  code.push_back(Ins(WordB)); break;
            case Node::NWordB: code.push_back(Ins(NWordB)); break;
            case Node::Back:   { Ins i(Back); i.x = x.idx; code.push_back(i); break; }
            case Node::Cat:    for (int k : x.kids) emit(k); break;
            case Node::Group: {
                Ins i(Open); i.x = x.idx; code.push_back(i);
                emit(x.kids[0]);
                i.op = Close; code.push_back(i);
                break;
            }
            case Node::Look: {
                size_t at = code.size(); Ins i(Look); i.neg = x.neg; code.push_back(i);
                emit(x.kids[0]);
                code.push_back(Ins(LookEnd));
                code[at].x = (int)code.size();
                break;
            }
            case Node::Alt: {
                std::vector<size_t> out;
                for (size_t k = 0; k < x.kids.size(); ++k) {
                    if (k + 1 == x.kids.size()) { emit(x.kids[k]); break; }
                    size_t at = code.size(); code.push_back(Ins(Split));
                    emit(x.kids[k]);
                    out.push_back(code.size()); code.push_back(Ins(Jmp));
                    code[at].x = (int)code.size();
                }
                for (size_t at : out) code[at].x = (int)code.size();
                break;
            }
            case Node::Repeat: {
                const Node& c = nodes[(size_t)x.kids[0]];
                if (c.k == Node::Unit) {
                    Ins i(Run); i.unit = c.unit; i.ch = icase ? plainChar(c.ch) : c.ch; i.x = c.idx;
                    i.lo = x.lo; i.hi = x.hi; i.greedy = x.greedy; code.push_back(i);
                    break;
                }
                int k = loops++;
                Ins i(LoopInit); i.y = k; code.push_back(i);
                size_t top = code.size();
                Ins t(LoopTest); t.y = k; t.lo = x.lo; t.hi = x.hi; t.greedy = x.greedy; code.push_back(t);
                Ins e(LoopEnter); e.y = k; code.push_back(e);
                emit(x.kids[0]);
                Ins m(LoopNext); m.y = k; m.lo = x.lo; m.x = (int)top; code.push_back(m);
                code[top].x = (int)code.size();
                break;
            }
        }
    }
    static char16_t up(char16_t c) { return c < 128 ? (char16_t)((c >= 'a' && c <= 'z') ? c - 32 : c) : (char16_t)foldCp(c, true); }
    static char16_t lo(char16_t c) { return c < 128 ? (char16_t)((c >= 'A' && c <= 'Z') ? c + 32 : c) : (char16_t)foldCp(c, false); }
    // What makes two characters the same when IgnoreCase is on. VBScript takes a
    // capital I with a dot for an i here, and even \w matches it.
    static char16_t plainChar(char16_t c) { return c == 0x130 ? u'i' : c == 0x1C5 || c == 0x1C8 || c == 0x1CB || c == 0x1F2 ? (char16_t)(c + 1) : lo(c); }
    static bool isWord(char16_t c) { return c < 128 ? std::isalnum((unsigned char)c) || c == '_' : c == 0x130; }
    static bool isLineEnd(char16_t c) { return c == '\n' || c == '\r' || c == 0x2028 || c == 0x2029; }
    bool one(Code unitOp, char16_t ch, int set, char16_t c) const {
        if (unitOp == Char) return (icase ? plainChar(c) : c) == ch;
        if (unitOp == Any) return c != '\n';
        const CharSet& cs = sets[(size_t)set];
        bool in = cs.raw(c) || (icase && (cs.raw(plainChar(c)) || cs.raw(up(plainChar(c)))));
        return in != cs.neg;
    }
    void setCap(int k, int v) { push({0, k, (*caps)[(size_t)k], 0}); (*caps)[(size_t)k] = v; }
    void setReg(int k, int v) { push({0, -1 - k, regs[(size_t)k], 0}); regs[(size_t)k] = v; }
    void push(const Entry& e) {
        if (stack.size() > 20000000) raiseErr(5017, "Regular expression too complex for this text");
        stack.push_back(e);
    }
    // Run the program from pc at text position i. `base` marks where this run's
    // part of the stack begins (look-ahead runs nested).
    bool run(int pc, int i, int& end) {
        const size_t base = stack.size();
        while (true) {
            if (++steps > 100000000L) raiseErr(5017, "Regular expression too complex for this text");
            const Ins& x = code[(size_t)pc];
            bool ok = true;
            switch (x.op) {
                case Char: case Any: case Set:
                    ok = i < n && one(x.op, x.ch, x.x, s[i]);
                    if (ok) { ++i; ++pc; }
                    break;
                case Bol: ok = i == 0 || (multiline && isLineEnd(s[i - 1])); ++pc; break;
                case Eol: ok = i == n || (multiline && isLineEnd(s[i])); ++pc; break;
                case WordB: case NWordB: {
                    bool a = i > 0 && isWord(s[i - 1]), b = i < n && isWord(s[i]);
                    ok = (a != b) == (x.op == WordB); ++pc; break;
                }
                case Open:  setReg(loops * 2 + x.x, i); ++pc; break;  // until it closes, the group keeps its previous text
                case Close: setCap(x.x * 2, regs[(size_t)(loops * 2 + x.x)]); setCap(x.x * 2 + 1, i); ++pc; break;
                case Split: push({1, x.x, i, 0}); ++pc; break;
                case Jmp:   pc = x.x; break;
                case Back: {
                    int a = (*caps)[(size_t)x.x * 2], b = (*caps)[(size_t)x.x * 2 + 1];
                    if (a >= 0 && b >= 0) {
                        if (i + (b - a) > n) { ok = false; break; }
                        for (int k = a; k < b && ok; ++k) ok = icase ? plainChar(s[k]) == plainChar(s[i + k - a]) : s[k] == s[i + k - a];
                        if (ok) i += b - a;
                    }
                    ++pc; break;
                }
                case Look: {
                    size_t mark = stack.size(); int e2;
                    bool m = run(pc + 1, i, e2);
                    if (m && !x.neg) {                               // keep its captures, forget its alternatives
                        size_t w = mark;
                        for (size_t r = mark; r < stack.size(); ++r) if (stack[r].kind == 0) stack[w++] = stack[r];
                        stack.resize(w);
                    } else unwind(mark);
                    ok = m != x.neg; pc = x.x; break;
                }
                case LookEnd: case Match: end = i; return true;
                case Run: {
                    int most = x.hi < 0 ? n - i : std::min(x.hi, n - i), k = 0;
                    if (!x.greedy) most = std::min(most, x.lo);
                    if (most < x.lo) { ok = false; break; }
                    while (k < most && one(x.unit, x.ch, x.x, s[i + k])) ++k;
                    if (k < x.lo) { ok = false; break; }
                    if (x.greedy) { if (k > x.lo) push({2, pc + 1, i + x.lo, i + k - 1}); }
                    else push({3, pc, i + k, x.hi < 0 ? -1 : x.hi - k});
                    i += k; ++pc; break;
                }
                case LoopInit:  setReg(x.y * 2, 0); setReg(x.y * 2 + 1, -1); ++pc; break;
                case LoopTest: {
                    int c = regs[(size_t)x.y * 2];
                    if (c < x.lo) ++pc;
                    else if (x.hi >= 0 && c >= x.hi) pc = x.x;
                    else if (x.greedy) { push({1, x.x, i, 0}); ++pc; }
                    else { push({1, pc + 1, i, 0}); pc = x.x; }
                    break;
                }
                case LoopEnter: setReg(x.y * 2 + 1, i); ++pc; break;
                case LoopNext:
                    if (i == regs[(size_t)x.y * 2 + 1] && regs[(size_t)x.y * 2] >= x.lo) { ok = false; break; }   // an empty turn gets nowhere
                    setReg(x.y * 2, regs[(size_t)x.y * 2] + 1); pc = x.x; break;
            }
            if (ok) continue;
            // Back up to the most recent alternative.
            while (true) {
                if (stack.size() == base) return false;
                Entry e = stack.back(); stack.pop_back();
                if (e.kind == 0) { undo(e); continue; }
                if (e.kind == 1) { pc = e.a; i = e.b; break; }
                if (e.kind == 2) { if (e.c > e.b) stack.push_back({2, e.a, e.b, e.c - 1}); pc = e.a; i = e.c; break; }
                const Ins& r = code[(size_t)e.a];                    // a lazy run takes one more
                if (e.c == 0 || e.b >= n || !one(r.unit, r.ch, r.x, s[e.b])) continue;
                stack.push_back({3, e.a, e.b + 1, e.c < 0 ? -1 : e.c - 1});
                pc = e.a + 1; i = e.b + 1; break;
            }
            ++steps;
        }
    }
    void undo(const Entry& e) { if (e.a >= 0) (*caps)[(size_t)e.a] = e.b; else regs[(size_t)(-1 - e.a)] = e.b; }
    void unwind(size_t to) { while (stack.size() > to) { Entry e = stack.back(); stack.pop_back(); if (e.kind == 0) undo(e); } }
};

struct SubMatchesObject : IObject {
    std::vector<Value> items;
    std::string typeName() const override { return "ISubMatches"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "count") return Value::count(items.size());
        if (!n.empty() && n != "item") errMember(name);
        long long i = needInt(in, a, 0, "");
        if (i < 0 || i >= (long long)items.size()) errBadCall();
        return items[(size_t)i];
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& v : items) if (!each(v)) break;
        return true;
    }
};
struct MatchObject : IObject {
    std::string value; int index = 0, length = 0;
    std::shared_ptr<SubMatchesObject> subs = std::make_shared<SubMatchesObject>();
    std::string typeName() const override { return "IMatch2"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n.empty() ? "value" : n, name, "");
        if (n.empty() || n == "value") return Value::str(value);
        if (n == "firstindex") return Value::integer(index);
        if (n == "length")     return Value::integer(length);
        if (n == "submatches") return a.empty() ? Value::object(subs) : subs->get(in, "", a);
        errMember(name);
    }
    bool tryDefault(Interpreter&, Value& out) override { out = Value::str(value); return true; }
};
struct MatchesObject : IObject {
    std::vector<Value> items;
    std::string typeName() const override { return "IMatchCollection2"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "count") return Value::count(items.size());
        if (!n.empty() && n != "item") errMember(name);
        long long i = needInt(in, a, 0, "");
        if (i < 0 || i >= (long long)items.size()) errBadCall();
        return items[(size_t)i];
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& v : items) if (!each(v)) break;
        return true;
    }
};
struct RegExpObject : IObject {
    std::string pattern; bool global = false, icase = false, multi = false, ready = false;
    Regex rx;
    std::string typeName() const override { return "IRegExp2"; }
    void prepare() { if (!ready) { rx.compile(pattern, icase, multi); ready = true; } }
    // Call f(captures) per match: the first one, or all of them when Global.
    template <class F> void eachMatch(const std::u16string& t, bool all, F f) {
        prepare();
        std::vector<int> cap; size_t at = 0;
        while (at <= t.size() && rx.search(t, at, cap)) {
            f(cap);
            if (!all) break;
            at = (size_t)cap[1] + (cap[1] == cap[0] ? 1 : 0);        // an empty match moves on by one
        }
    }
    // What takes the place of a match: a text in which $1, $&, $`, $' and $$ mean something ...
    static void fill(std::u16string& out, const std::u16string& r, const std::u16string& t, const std::vector<int>& c) {
        const int groups = (int)c.size() / 2 - 1;
        for (size_t i = 0; i < r.size(); ++i) {
            char16_t d = i + 1 < r.size() ? r[i + 1] : (char16_t)0;
            if (r[i] != '$' || !d) { out += r[i]; continue; }
            if (d == '$')      { out += u'$'; ++i; }
            else if (d == '&') { out.append(t, (size_t)c[0], (size_t)(c[1] - c[0])); ++i; }
            else if (d == '`') { out.append(t, 0, (size_t)c[0]); ++i; }
            else if (d == '\'') { out.append(t, (size_t)c[1], std::u16string::npos); ++i; }
            else if (d >= '0' && d <= '9') {                         // $1 or $12
                int g = d - '0'; size_t used = 1;
                if (i + 2 < r.size() && r[i + 2] >= '0' && r[i + 2] <= '9' && g * 10 + (r[i + 2] - '0') <= groups) { g = g * 10 + (r[i + 2] - '0'); used = 2; }
                if (g < 1 || g > groups) { out += r[i]; continue; }
                int x = c[(size_t)g * 2], y = c[(size_t)g * 2 + 1];
                if (x >= 0 && y >= 0) out.append(t, (size_t)x, (size_t)(y - x));
                i += used;
            } else out += r[i];
        }
    }
    // ... or what a function (GetRef) makes of the match, its groups, its place and the whole text.
    static std::u16string ask(Interpreter& in, const Value& f, const std::u16string& t, const std::vector<int>& c) {
        Args a;
        for (size_t k = 0; k < c.size(); k += 2) a.push_back(group(t, c, k / 2));
        a.push_back(Value::integer(c[0])); a.push_back(Value::str(fromUtf16(t)));
        return toUtf16(in.textOf(f.obj()->get(in, std::string(), a)));
    }
    static Value group(const std::u16string& t, const std::vector<int>& c, size_t k) {        // Empty when it took no part
        const int x = c[k * 2], y = c[k * 2 + 1];
        return x < 0 || y < 0 ? Value::empty() : Value::str(fromUtf16(t.data() + x, (size_t)(y - x)));
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "replace2");
        if (n == "pattern")    return Value::str(pattern);
        if (n == "global")     return Value::boolean(global);
        if (n == "ignorecase") return Value::boolean(icase);
        if (n == "multiline")  return Value::boolean(multi);
        if (n == "test") {
            bool hit = false;
            eachMatch(toUtf16(needStr(in, a, 0, name)), false, [&](const std::vector<int>&) { hit = true; });
            return Value::boolean(hit);
        }
        if (n == "execute") {
            std::u16string t = toUtf16(needStr(in, a, 0, name));
            auto res = std::make_shared<MatchesObject>();
            eachMatch(t, global, [&](const std::vector<int>& c) {
                auto m = std::make_shared<MatchObject>();
                m->index = c[0]; m->length = c[1] - c[0]; m->value = group(t, c, 0).s();
                for (size_t k = 1; k * 2 < c.size(); ++k) m->subs->items.push_back(group(t, c, k));
                res->items.push_back(Value::object(m));
            });
            return Value::object(res);
        }
        if (n == "replace") {
            const Value& w = need(a, 1, name);
            const bool function = w.isObject() && w.ref;
            const Value with = function ? w : plain(in, w);
            const std::u16string t = toUtf16(needStr(in, a, 0, name)), r = function ? std::u16string() : toUtf16(with.toStr());
            std::vector<std::vector<int>> found;                     // all of them first: the function may use this very object
            eachMatch(t, global, [&](const std::vector<int>& c) { found.push_back(c); });
            std::u16string out; size_t done = 0;
            for (const std::vector<int>& c : found) {
                out.append(t, done, (size_t)c[0] - done);
                if (function) out += ask(in, with, t, c); else fill(out, r, t, c);
                done = (size_t)c[1];
            }
            out.append(t, done, std::u16string::npos);
            return Value::str(fromUtf16(out));
        }
        errMember(name);
    }
    void set(Interpreter&, const std::string& name, Args&, const Value& v, bool) override {
        std::string n = toLower(name);
        if (n == "pattern")         pattern = notNull(v).toStr();
        else if (n == "global")     { global = notNull(v).toBool(); return; }
        else if (n == "ignorecase") icase = notNull(v).toBool();
        else if (n == "multiline")  multi = notNull(v).toBool();
        else errMember(name);
        ready = false;
    }
};

// ------------------------------------------------------------ files
// ---- platform services ----
struct DirItem { std::string name; bool dir = false, link = false; double size = 0; };       // link: a junction or symbolic link
static int itemKind(const std::string& path);                        // 0 nothing there, 1 a file, 2 a folder
static bool isLink(const std::string& path);
static bool isBadName(const std::string& path);                      // no file can have this name
static std::error_code listFolder(const std::string& dir, std::vector<DirItem>& out);
static std::error_code removeItem(const std::string& path, bool dir);         // a file, an empty folder, or a link
static std::error_code makeOneFolder(const std::string& path);
static std::error_code moveItem(const std::string& from, const std::string& to);
static std::error_code copyOneFile(const std::string& from, const std::string& to);
static bool samePath(const std::string& a, const std::string& b);    // one and the same file or folder
static double fileSize(const std::string& path);
static FILE* openForWriting(const std::string& path, bool append);   // others may read it meanwhile, not write to it
static FILE* openForReading(const std::string& path);                // others may read and write it, not delete it
static std::string nameOnDisk(const std::string& path);             // how the disk spells the last part, or else as it is
static bool fileTimes(const std::string& path, double t[3]);         // created, accessed, modified; local time
static long fileAttributes(const std::string& path);                 // FileSystemObject bits
static void setFileAttributes(const std::string& path, long attr);
static std::string fileTypeName(const std::string& path, bool dir);
static std::string shortPath(const std::string& path);
static std::string fileVersion(const std::string& path);
static std::string windowsFolder(int which);                         // 0 Windows, 1 System, 2 Temp
struct DriveInfo { bool exists = false, ready = false; int type = 0; double total = 0, freeAll = 0, freeUser = 0; std::string fsName, label, share; long serial = 0; };
static DriveInfo driveInfo(const std::string& root);
static std::vector<std::string> driveRoots();
static bool setVolumeLabel(const std::string& root, const std::string& label);

namespace path {
    static bool hasWild(const std::string& p) { return fileName(p).find_first_of("*?") != std::string::npos; }
    static bool matches(const std::string& name, const std::string& pat) {          // * and ?
        std::u16string n = toUtf16(kSep == '\\' ? foldCase(name, false) : name), q = toUtf16(kSep == '\\' ? foldCase(pat, false) : pat);
        if (q == u"*.*") return true;
        size_t i = 0, j = 0, star = std::u16string::npos, mark = 0;
        while (i < n.size()) {
            if (j < q.size() && (q[j] == u'?' || q[j] == n[i]) && q[j] != u'*') { ++i; ++j; }
            else if (j < q.size() && q[j] == u'*') { star = j++; mark = i; }
            else if (star != std::u16string::npos) { j = star + 1; i = ++mark; }
            else return false;
        }
        while (j < q.size() && q[j] == u'*') ++j;
        return j == q.size();
    }
}
static bool isFile(const std::string& p)   { return !p.empty() && itemKind(p) == 1; }
static bool isFolder(const std::string& p) { return !p.empty() && itemKind(p) == 2; }
[[noreturn]] static void raiseFs(const std::error_code& ec, const std::string& what) {
    long n = 57;
    if (ec == std::errc::no_such_file_or_directory) n = 53;
    else if (ec == std::errc::permission_denied || ec == std::errc::operation_not_permitted ||
             ec == std::errc::text_file_busy || ec == std::errc::device_or_resource_busy) n = 70;
    else if (ec == std::errc::file_exists || ec == std::errc::directory_not_empty) n = 58;
    else if (ec == std::errc::no_space_on_device) n = 61;
#ifdef _WIN32
    switch (ec.value()) {
        case 2: n = 53; break;  case 3: case 53: case 67: case 161: case 206: case 267: n = 76; break;
        case 5: case 17: case 19: case 32: case 33: n = 70; break;  case 80: case 183: case 145: n = 58; break;
        case 39: case 112: n = 61; break;  case 21: n = 71; break;  case 123: n = 52; break;  default: break;
    }
#endif
    raiseErr(n, standardError(n) + (what.empty() ? "" : ": '" + what + "'"));
}
// c:\windows -> C:\Windows: a path with every part spelled as it is on the disk. The
// last folder looked up is remembered, because scripts tend to stay in one.
static struct { std::string asked, real; } g_lastFolder;             // emptied when the script renames or removes something
static std::string upperDrive(std::string p);
static std::string realPath(const std::string& full) {
    if (kSep != '\\') return full;
    const std::string dir = path::parent(full);
    if (dir.empty()) return upperDrive(full);
    if (g_lastFolder.asked != dir) { std::string real = realPath(dir); g_lastFolder = {dir, real}; }
    const std::string& real = g_lastFolder.real;
    return real + (isSep(real.back()) ? "" : "\\") + nameOnDisk(full);
}
static std::string upperDrive(std::string p) { if (p.size() > 1 && p[1] == ':') p[0] = (char)std::toupper((unsigned char)p[0]); return p; }
[[noreturn]] static void noFile(const std::string& p)   { raiseErr(53, "File not found: '" + p + "'"); }
[[noreturn]] static void noFolder(const std::string& p) { raiseErr(76, "Path not found: '" + p + "'"); }
[[noreturn]] static void badName(const std::string& p)  { raiseErr(52, "Bad file name or number: '" + p + "'"); }

// The files or folders a specification names; wildcards only in its last part.
static std::vector<std::string> expandSpec(const std::string& spec, bool folders) {
    std::vector<std::string> out;
    if (!path::hasWild(spec)) { if (folders ? isFolder(spec) : isFile(spec)) out.push_back(spec); return out; }
    std::string dir = path::parent(spec), pat = path::fileName(spec);
    std::vector<DirItem> all;
    if (listFolder(dir, all)) noFolder(dir);
    for (auto& e : all) if (e.dir == folders && path::matches(e.name, pat)) out.push_back(path::join(dir, e.name));
    return out;                                                      // in the order of the disk
}
static bool endsInSep(const std::string& p) { return !p.empty() && isSep(p.back()); }
static bool wildFolder(const std::string& spec) { return path::parent(spec).find_first_of("*?") != std::string::npos; }
// Copying and moving look at the destination first: with a wildcard, or a "\" at its
// end, it has to be a folder that exists, and everything goes into it. Then the
// source, where a "\" at the end is not accepted.
static bool goesInto(const std::string& spec, const std::string& dest) {
    if (spec.empty() || dest.empty() || dest.find_first_of("*?") != std::string::npos || wildFolder(spec)) errBadCall();
    const bool into = spec.find_first_of("*?") != std::string::npos || endsInSep(dest);
    if (into && !isFolder(dest)) noFolder(dest);
    if (endsInSep(spec)) { if (spec.find_first_of("*?") != std::string::npos) badName(spec); noFolder(spec); }
    return into;
}
static void needParent(const std::string& to) { const std::string dir = path::parent(to); if (!dir.empty() && !isFolder(dir)) noFolder(to); }

// ---- TextStream ----
struct OutFile {
    FILE* f = nullptr; bool bad = false;
    OutFile() = default;
    OutFile(const OutFile&) = delete;
    OutFile& operator=(const OutFile&) = delete;
    ~OutFile() { close(); }
    bool open(const std::string& p, bool append) { f = openForWriting(p, append); return f != nullptr; }
    void write(const std::string& s) { if (!s.empty() && (!f || std::fwrite(s.data(), 1, s.size(), f) != s.size())) bad = true; }
    void flush() { if (!f || std::fflush(f) != 0) bad = true; }
    void close() { if (f) std::fclose(f); f = nullptr; }
};
// A file being read. It stays open and is read as the script goes along, so its
// size does not matter, nobody can delete it meanwhile, and what another program
// adds at the end comes along. The encoding shows from the text itself: a
// byte-order mark, else UTF-8, else -- line by line -- the ANSI code page.
struct FileSource : TextSource {
    FILE* f = nullptr;
    bool started = false, utf8 = false;                              // utf8: it holds characters that only UTF-8 explains
    bool wide = false, bigEndian = false;                            // UTF-16; `wide` also when that was asked for
    std::string raw;                                                 // read, not decoded yet
    double room = HUGE_VAL;                                          // read no further than this
    FileSource() = default;
    FileSource(const FileSource&) = delete;
    FileSource& operator=(const FileSource&) = delete;
    ~FileSource() override { close(); }
    void close() { if (f) std::fclose(f); f = nullptr; }
    bool mayGrow() const override { return true; }
    bool more() override {
        if (!f) return false;
        char b[32768];
        std::clearerr(f); std::fseek(f, 0, SEEK_CUR);                // the end of the file may have moved
        size_t n = std::fread(b, 1, room < (double)sizeof b ? (size_t)room : sizeof b, f);
        room -= (double)n;
        raw.append(b, n);
        decode(n == 0);
        return n > 0;
    }
private:
    bool starts(const char* mark, size_t n) const { return raw.compare(0, n, mark) == 0; }
    void decode(bool end) {
        if (!started) {
            if (raw.size() < 3 && !end) return;
            if (raw.empty()) return;
            started = true;
            if (starts("\xEF\xBB\xBF", 3)) { wide = false; utf8 = true; raw.erase(0, 3); }
            else if (starts("\xFF\xFE", 2) || starts("\xFE\xFF", 2)) { wide = true; bigEndian = raw[0] == '\xFE'; raw.erase(0, 2); }
        }
        if (wide) { decodeWide(end); return; }
        size_t cut = raw.size();
        if (isPlainAscii(raw.data(), cut)) { buf += raw; raw.clear(); return; }
        if (!end || utf8) {                                          // a character cut in two waits for its other half
            size_t k = 1;
            while (k < 4 && k < cut && ((unsigned char)raw[cut - k] & 0xC0) == 0x80) ++k;
            if (k <= cut && (unsigned char)raw[cut - k] >= 0xC0 && u8Step((unsigned char)raw[cut - k]) > k) cut -= k;
        }
        std::string part = raw.substr(0, cut);
        if (isValidUtf8(part)) { utf8 = utf8 || !isPlainAscii(part.data(), cut); buf += part; raw.erase(0, cut); return; }
        size_t from = 0;                                             // some line is not UTF-8
        for (size_t nl; (nl = raw.find('\n', from)) != std::string::npos; from = nl + 1) line8(raw.substr(from, nl + 1 - from));
        if (end || raw.size() - from > 1000000) { line8(raw.substr(from)); from = raw.size(); }
        raw.erase(0, from);
    }
    void line8(const std::string& s) { buf += isValidUtf8(s) ? s : ansiToUtf8(s); }
    void decodeWide(bool end) {
        auto unit = [&](size_t i) { unsigned a = (unsigned char)raw[i], b = (unsigned char)raw[i + 1]; return (char16_t)(bigEndian ? a << 8 | b : b << 8 | a); };
        size_t n = raw.size() / 2;
        if (n && !end && unit(2 * n - 2) >= 0xD800 && unit(2 * n - 2) < 0xDC00) --n;       // half of a pair
        std::u16string w; w.reserve(n);
        for (size_t k = 0; k < n; ++k) w += unit(2 * k);
        buf += fromUtf16(w);
        raw.erase(0, 2 * n);
    }
};
// The encoding of an existing file, for adding to it. Looking at both ends is
// enough, and keeps logging to a large file fast.
static TextEnc encodingOf(const std::string& p) {
    std::string head, tail; TextEnc e = TextEnc::Utf8;
    if (FILE* f = openForReading(p)) {
        char b[32768];
        head.assign(b, std::fread(b, 1, sizeof b, f));
        if (head.size() == sizeof b && std::fseek(f, -(long)sizeof b, SEEK_END) == 0) tail.assign(b, std::fread(b, 1, sizeof b, f));
        std::fclose(f);
    }
    const bool cutHead = !tail.empty();
    size_t from = 0; while (from < 3 && from < tail.size() && ((unsigned char)tail[from] & 0xC0) == 0x80) ++from;
    size_t n = head.size(); for (int k = 0; cutHead && k < 4 && n > 0 && (unsigned char)head[n - 1] >= 0x80; ++k) --n;
    if (n >= 2) { decodeText(head.substr(0, n), &e); if (e != TextEnc::Utf8) return e; }
    decodeText(head.substr(0, n) + tail.substr(from), &e);
    return e;
}
struct TextStreamObject : IObject {
    FileSource src;                  // reading
    OutFile out;                     // writing
    bool reading = true, open = true;
    TextEnc enc = TextEnc::Utf8;
    WritePos at;
    std::string added;                                               // the file text is added to, until Line or Column is asked for
    double before = 0;                                               // its size at the time
    std::string typeName() const override { return "TextStream"; }
    void countBefore() {
        if (added.empty()) return;
        FileSource old; old.f = openForReading(added); added.clear();
        if (!old.f) return;
        old.room = before;
        WritePos was;
        while (!old.atEnd()) was.add(old.read(65536));
        if (at.line == 1) at.column += was.column - 1;
        at.line += was.line - 1;
    }

    static ObjectPtr openRead(const std::string& p, long long format) {
        if (!isFile(p)) { if (isFolder(p)) raiseErr(70, "Permission denied: '" + p + "'"); noFile(p); }
        auto t = std::make_shared<TextStreamObject>();
        t->src.f = openForReading(p);
        if (!t->src.f) raiseErr(70, "Permission denied: '" + p + "'");
        t->src.wide = format == -1;
        return t;
    }
    // Text is written as UTF-8 unless Unicode (UTF-16 with a byte-order mark) was
    // asked for. Appending keeps to the encoding the file already has.
    static ObjectPtr openWrite(const std::string& p, bool append, long long format) {
        auto t = std::make_shared<TextStreamObject>();
        t->reading = false;
        t->enc = format == -1 ? TextEnc::Utf16LE : TextEnc::Utf8;
        bool fresh = !append;
        if (append) {
            if (fileSize(p) <= 0) fresh = true;
            else if (TextEnc e = encodingOf(p); format != -1 || (e != TextEnc::Utf8 && e != TextEnc::Ansi)) t->enc = e;
        }
        std::string dir = path::parent(p);
        if (!dir.empty() && !isFolder(dir)) noFolder(p);
        if (!fresh) { t->added = path::absolute(p); t->before = fileSize(p); }
        if (!t->out.open(p, append)) { if (isBadName(p)) badName(p); raiseErr(70, "Permission denied: '" + p + "'"); }
        if (fresh && t->enc == TextEnc::Utf16LE) { t->out.write("\xFF\xFE"); t->out.flush(); }
        return t;
    }
    void put(const std::string& s) {
        if (reading) raiseErr(54, "Bad file mode");
        if (enc == TextEnc::Utf16LE || enc == TextEnc::Utf16BE) {
            std::string b;
            for (char16_t c : toUtf16(s)) {
                char lo = (char)(c & 0xFF), hi = (char)(c >> 8);
                if (enc == TextEnc::Utf16LE) { b += lo; b += hi; } else { b += hi; b += lo; }
            }
            out.write(b);
        } else out.write(enc == TextEnc::Ansi ? utf8ToAnsi(s) : s);
        out.flush();                                                 // others may read the file while it is open
        if (out.bad) { out.bad = false; raiseErr(61, "Disk full"); }
        at.add(s);
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        Value v;
        limitArgs(a, n, name, "");
        if (n == "close") { open = false; out.close(); src.close(); return v; }
        if (!open) raiseErr(91, "Object variable not set");
        if (reading) { if (src.member(in, n, name, a, v)) return v; }
        else {
            if (n == "write")           { need(a, 0, name); put(streamText(in, a)); return v; }
            if (n == "writeline")       { put(streamText(in, a) + kEol); return v; }
            if (n == "writeblanklines") {
                long long k = needInt(in, a, 0, name);
                if (k < 0) errBadCall();
                std::string s;
                for (; k > 0; --k) s += kEol;
                put(s);
                return v;
            }
            if (n == "line" || n == "column") { countBefore(); return Value::integer((int32_t)(n == "line" ? at.line : at.column)); }
        }
        if (n.rfind("write", 0) == 0 || n.rfind("read", 0) == 0 || n.rfind("skip", 0) == 0 || n.rfind("atend", 0) == 0) raiseErr(54, "Bad file mode");
        errMember(name);
    }
};

// ---- operations shared by FileSystem, File and Folder ----
static void clearReadOnly(const std::string& p) { long at = fileAttributes(p); if (at & 1) setFileAttributes(p, at & ~1L); }
// One file, one empty folder, or a link: then the link goes and what it points to stays.
static void deleteOne(const std::string& p, bool dir, bool force) {
    if (force) clearReadOnly(p);
    else if (fileAttributes(p) & 1) raiseErr(70, "Permission denied: '" + p + "'");
    std::error_code ec = removeItem(p, dir);
    if (ec) raiseFs(ec, p);
    if (dir) g_lastFolder = {};
}
static void deleteFiles(const std::string& spec, bool force) {
    if (spec.empty()) errBadCall();
    if (wildFolder(spec)) badName(spec);
    std::vector<std::string> v = expandSpec(spec, false);
    if (v.empty() && !(isFolder(spec) && !endsInSep(spec))) noFile(spec);      // the name of a folder: nothing happens, as in VBScript
    for (auto& f : v) deleteOne(f, false, force);
}
static void deleteTree(const std::string& dir, bool force) {
    std::vector<DirItem> all;
    std::error_code ec = listFolder(dir, all);
    if (ec) raiseFs(ec, dir);
    for (auto& e : all) {
        std::string p = path::join(dir, e.name);
        if (e.dir && !e.link) deleteTree(p, force); else deleteOne(p, e.dir, force);
    }
    deleteOne(dir, true, force);
}
static void deleteFolders(const std::string& spec, bool force) {
    if (spec.empty()) errBadCall();
    if (wildFolder(spec)) badName(spec);
    if (path::trimmed(spec) != spec) { if (spec.find_first_of("*?") != std::string::npos) badName(spec); noFolder(spec); }      // "x\" is not accepted here
    std::vector<std::string> v = expandSpec(spec, true);
    if (v.empty() && !isFile(spec)) noFolder(spec);                  // the name of a file: nothing happens
    for (auto& d : v) {
        if (path::fileName(d).empty() || path::fileName(path::absolute(d)).empty()) raiseErr(70, "Permission denied: '" + d + "'");   // a whole drive
        if (isLink(d)) deleteOne(d, true, force); else deleteTree(d, force);
    }
}
static void copyFile(const std::string& f, const std::string& to, bool overwrite) {
    if (isFolder(to)) raiseErr(70, "Permission denied: '" + to + "'");
    if (isFile(to)) {
        if (!overwrite) raiseErr(58, "File already exists: '" + to + "'");
        if (samePath(f, to)) return;
        if (fileAttributes(to) & 1) raiseErr(70, "Permission denied: '" + to + "'");
    }
    std::error_code ec = copyOneFile(f, to);
    if (ec) raiseFs(ec, to);
}
// A file that is copied or moved to an existing folder goes into it, with or without a "\"
// at the end of the name. (VBScript insists on it: error 70 or 58.)
static bool fileInto(const std::string& spec, const std::string& dest) { return goesInto(spec, dest) || isFolder(dest); }
static void copyFiles(const std::string& spec, const std::string& dest, bool overwrite) {
    const bool into = fileInto(spec, dest);
    std::vector<std::string> v = expandSpec(spec, false);
    if (v.empty()) noFile(spec);
    for (auto& f : v) {
        const std::string to = into ? path::join(dest, path::fileName(f)) : dest;
        needParent(to);
        copyFile(f, to, overwrite);
    }
}
static void copyTree(const std::string& src, const std::string& to, bool overwrite) {
    std::vector<DirItem> all;
    std::error_code ec = listFolder(src, all);
    if (ec) raiseFs(ec, src);
    if (!isFolder(to)) { ec = makeOneFolder(to); if (ec) raiseFs(ec, to); }
    for (auto& e : all) {
        std::string from = path::join(src, e.name), target = path::join(to, e.name);
        if (e.dir) copyTree(from, target, overwrite); else copyFile(from, target, overwrite);
    }
}
static bool isInside(const std::string& child, const std::string& parent) {
    std::string a = foldCase(path::absolute(child), false) + kSep, b = foldCase(path::absolute(parent), false) + kSep;
    return a.size() > b.size() && a.compare(0, b.size(), b) == 0;
}
static void copyFolders(const std::string& spec, const std::string& dest, bool overwrite) {
    const bool into = goesInto(spec, dest);
    std::vector<std::string> v = expandSpec(spec, true);
    if (v.empty()) noFolder(spec);
    for (auto& d : v) {
        // CopyFolder "a", "b" makes b a copy of a; "b\" puts the copy inside b.
        const std::string to = into ? path::join(dest, path::fileName(d)) : dest;
        needParent(to);
        if (isInside(to, d)) errBadCall();
        if (samePath(d, to)) continue;
        if (isFile(to) || (isFolder(to) && !overwrite)) raiseErr(58, "File already exists: '" + to + "'");
        copyTree(d, to, overwrite);
    }
}
static void moveItems(const std::string& spec, const std::string& dest, bool folders) {
    const bool into = folders ? goesInto(spec, dest) : fileInto(spec, dest);
    if (folders) g_lastFolder = {};
    std::vector<std::string> v = expandSpec(spec, folders);
    if (v.empty()) { if (folders) noFolder(spec); noFile(spec); }
    for (auto& f : v) {
        const std::string to = into ? path::join(dest, path::fileName(f)) : dest;
        needParent(to);
        if (folders && isInside(to, f)) errBadCall();
        if (itemKind(to) && !samePath(f, to)) raiseErr(58, "File already exists: '" + to + "'");      // the same: only its spelling changes
        std::error_code ec = moveItem(f, to);
        if (!ec) continue;
        auto disk = [](const std::string& p) { return foldCase(path::drive(path::absolute(p)), false); };
        if (ec != std::errc::cross_device_link && disk(f) == disk(to)) raiseFs(ec, f);
        if (folders) { copyTree(f, to, false); deleteTree(f, true); }  // to another drive
        else { copyFile(f, to, false); deleteFiles(f, true); }
    }
}
static Value createFolder(const std::string& p);
static ObjectPtr createTextFile(const std::string& p, bool overwrite, bool unicode) {
    if (p.empty()) errBadCall();
    if (endsInSep(p)) noFolder(p);
    if (isFolder(p)) raiseErr(70, "Permission denied: '" + p + "'");
    if (!overwrite && isFile(p)) raiseErr(58, "File already exists: '" + p + "'");
    return TextStreamObject::openWrite(p, false, unicode ? -1 : 0);
}
static ObjectPtr openTextFile(const std::string& p, long long mode, bool create, long long format) {
    if (p.empty() || (mode != 1 && mode != 2 && mode != 8) || format < -2 || format > 0) errBadCall();
    if (!isFile(p)) {
        if (isFolder(p)) raiseErr(70, "Permission denied: '" + p + "'");
        std::string dir = path::parent(p);
        if (!dir.empty() && !isFolder(dir)) noFolder(p);
        if (isBadName(p)) badName(p);
        if (!create) noFile(p);
        if (mode == 1) TextStreamObject::openWrite(p, false, format);  // an empty file, then read it
    }
    if (mode == 1) return TextStreamObject::openRead(p, format);
    return TextStreamObject::openWrite(p, mode == 8, format);
}

struct DriveObject;
static Value makeDrive(const std::string& p);
// ---- File and Folder ----
struct FileItem : IObject {
    std::string full, real; bool dir;                                // the path as it was given, and as the disk spells it
    FileItem(std::string p, bool d) : full(std::move(p)), dir(d) {}
    std::string typeName() const override { return dir ? "Folder" : "File"; }
    const std::string& shown() { if (real.empty()) real = realPath(full); return real; }      // also when it is gone, unlike VBScript
    bool tryDefault(Interpreter&, Value& out) override { out = Value::str(shown()); return true; }
    static double folderSize(const std::string& d) {
        double sum = 0; std::vector<DirItem> all;
        listFolder(d, all);
        for (auto& e : all) if (!e.link) sum += e.dir ? folderSize(path::join(d, e.name)) : e.size;
        return sum;
    }
    void check() const { if (dir ? !isFolder(full) : !isFile(full)) { if (dir) noFolder(full); noFile(full); } }
    Value get(Interpreter& in, const std::string& name, Args& a) override;
    void set(Interpreter&, const std::string& name, Args&, const Value& v, bool) override {
        std::string n = toLower(name);
        if (n == "name") {
            std::string nm = notNull(v).toStr();
            if (nm.empty() || nm.find_first_of(kSep == '\\' ? "\\/*?" : "/") != std::string::npos) errBadCall();
            if (kSep == '\\' && nm.find_first_of(":\"<>|") != std::string::npos) badName(nm);
            std::string to = path::join(path::parent(full), nm);
            if (itemKind(to) && !samePath(to, full)) raiseErr(58, "File already exists: '" + to + "'");
            std::error_code ec = moveItem(full, to);
            if (ec) raiseFs(ec, full);
            full = path::absolute(to); real.clear(); g_lastFolder = {};         // "a." has become "a"
        } else if (n == "attributes") { check(); setFileAttributes(full, notNull(v).toLong()); }
        else errReadOnly(name);
    }
};
static Value makeItem(const std::string& p, bool dir) { return Value::object(std::make_shared<FileItem>(path::absolute(p), dir)); }
static Value makeRealItem(const std::string& p, bool dir) {          // p is spelled as on the disk already
    auto i = std::make_shared<FileItem>(p, dir); i->real = p;
    return Value::object(i);
}
static Value createFolder(const std::string& p0) {
    std::string p = path::trimmed(p0);
    if (p.empty()) errBadCall();
    g_lastFolder = {};
    if (itemKind(p)) raiseErr(58, "File already exists: '" + p + "'");
    std::string dir = path::parent(p);
    if (!dir.empty() && !isFolder(dir)) noFolder(p);
    std::error_code ec = makeOneFolder(p);
    if (ec) raiseFs(ec, p);
    return makeItem(p, true);
}
// Folder.Files and Folder.SubFolders
struct ItemsObject : IObject {
    std::string dir; bool folders;
    ItemsObject(std::string d, bool f) : dir(std::move(d)), folders(f) {}
    std::string typeName() const override { return folders ? "Folders" : "Files"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    std::vector<std::string> list() const {
        std::vector<std::string> v; std::vector<DirItem> all;
        std::error_code ec = listFolder(dir, all);
        if (ec) raiseFs(ec, dir);
        for (auto& e : all) if (e.dir == folders) v.push_back(path::join(dir, e.name));
        std::sort(v.begin(), v.end(), [](const std::string& a, const std::string& b) { return foldCase(a, true) < foldCase(b, true); });
        return v;
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "count") return Value::count(list().size());
        if (n.empty() || n == "item") {
            const Value k = in.valueOf(need(a, 0, ""));              // by name only: no number, path or wildcard
            if (!k.isString() || k.s().empty() || k.s().find_first_of("\\/*?") != std::string::npos) errBadCall();
            std::string p = path::join(dir, k.s());
            if (folders ? !isFolder(p) : !isFile(p)) { if (folders) noFolder(p); noFile(p); }
            return makeItem(p, folders);
        }
        if (n == "add" && folders) return createFolder(path::join(dir, needStr(in, a, 0, name)));
        errMember(name);
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& p : list()) if (itemKind(p) && !each(makeRealItem(p, folders))) break;        // not what went meanwhile
        return true;
    }
};
static Value folderDrive(const std::string& full);
Value FileItem::get(Interpreter& in, const std::string& name, Args& a) {
    std::string n = toLower(name);
    limitArgs(a, n.empty() ? "path" : n, name, "copy2 createtextfile3 openastextstream2");
    if (n.empty() || n == "path") return Value::str(shown());
    if (n == "name")      return Value::str(path::fileName(shown()));
    if (n == "parentfolder") { std::string p = path::parent(shown()); return p.empty() ? Value::nothing() : makeRealItem(p, true); }
    if (n == "drive")     return folderDrive(full);
    check();
    if (n == "delete")    { bool f = optBool(in, a, 0, false); if (dir) deleteFolders(full, f); else deleteFiles(full, f); return Value::empty(); }
    if (n == "size") {
        double s = dir ? folderSize(full) : fileSize(full);
        return s <= INT32_MAX ? Value::integer((int32_t)s) : Value::big((long long)s);
    }
    if (n == "type")      return Value::str(fileTypeName(full, dir));
    if (n == "shortname") return Value::str(path::fileName(shortPath(full)));
    if (n == "shortpath") return Value::str(upperDrive(shortPath(full)));
    if (n == "attributes") return Value::integer((int32_t)fileAttributes(full));
    if (n == "datecreated" || n == "datelastaccessed" || n == "datelastmodified") {
        double t[3];
        if (!fileTimes(full, t)) raiseErr(70, "Permission denied: '" + full + "'");
        return Value::date(t[n == "datecreated" ? 0 : n == "datelastaccessed" ? 1 : 2]);
    }
    if (n == "copy") {
        std::string to = osPath(needStr(in, a, 0, name)); bool ow = optBool(in, a, 1, true);
        if (dir) copyFolders(full, to, ow); else copyFiles(full, to, ow);
        return Value::empty();
    }
    if (n == "move") {
        std::string to = osPath(needStr(in, a, 0, name));
        std::string now = path::absolute(endsInSep(to) || (!dir && isFolder(to)) ? path::join(to, path::fileName(full)) : to);
        moveItems(full, to, dir);
        full = now; real.clear();
        return Value::empty();
    }
    if (!dir) {
        if (n == "openastextstream") return Value::object(openTextFile(full, optInt(in, a, 0, 1), false, optInt(in, a, 1, 0)));
        errMember(name);
    }
    if (n == "isrootfolder") return Value::boolean(path::parent(full).empty());
    if (n == "files" || n == "subfolders") {
        auto items = std::make_shared<ItemsObject>(shown(), n == "subfolders");
        return a.empty() ? Value::object(items) : items->get(in, "", a);
    }
    auto inside = [&](size_t k) { return path::join(full, osPath(needStr(in, a, k, name))); };
    if (n == "createtextfile") return Value::object(createTextFile(inside(0), optBool(in, a, 1, true), optBool(in, a, 2, false)));
    if (n == "createfolder")   return createFolder(inside(0));
    if (n == "fileexists")     return Value::boolean(isFile(inside(0)));
    if (n == "folderexists")   return Value::boolean(isFolder(inside(0)));
    if (n == "getfolder")      { std::string p = inside(0); if (!isFolder(p)) noFolder(p); return makeItem(p, true); }
    if (n == "getfile")        { std::string p = inside(0); if (!isFile(p)) noFile(p); return makeItem(p, false); }
    errMember(name);
}

// ---- Drives ----
struct DriveObject : IObject {
    std::string root;                                                // "C:\", "\\server\share\" or "/"
    explicit DriveObject(std::string r) : root(std::move(r)) {}
    std::string typeName() const override { return "Drive"; }
    std::string shown() const { return path::drive(root); }
    bool tryDefault(Interpreter&, Value& out) override { out = Value::str(shown()); return true; }
    static Value amount(double d) { return Value::number(d); }
    Value get(Interpreter&, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n.empty() ? "path" : n, name, "");
        if (n.empty() || n == "path") return Value::str(shown());
        if (n == "driveletter") { std::string d = shown(); return Value::str(d.size() == 2 && d[1] == ':' ? d.substr(0, 1) : std::string()); }
        if (n == "rootfolder")  return Value::object(std::make_shared<FileItem>(root, true));
        DriveInfo i = driveInfo(root);
        if (n == "drivetype") return Value::integer(i.type);
        if (n == "isready")   return Value::boolean(i.ready);
        if (n == "sharename") return Value::str(i.share);
        if (!i.ready) raiseErr(71, "Disk not ready");
        if (n == "totalsize")      return amount(i.total);
        if (n == "freespace")      return amount(i.freeAll);
        if (n == "availablespace") return amount(i.freeUser);
        if (n == "filesystem")     return Value::str(i.fsName);
        if (n == "volumename")     return Value::str(i.label);
        if (n == "serialnumber")   return Value::integer((int32_t)i.serial);
        errMember(name);
    }
    void set(Interpreter&, const std::string& name, Args&, const Value& v, bool) override {
        if (toLower(name) != "volumename") errReadOnly(name);
        if (!setVolumeLabel(root, notNull(v).toStr())) raiseErr(70, "Permission denied");
    }
};
static std::string driveRoot(const std::string& p) {                 // "c", "C:", "C:\x" -> "C:\"
    std::string d = upperDrive(p.size() == 1 && kSep == '\\' && isAlphaC(p[0]) ? p + ":" : path::drive(p));
    if (d.empty()) return d;
    if (!isSep(d.back())) d += kSep;
    return d;
}
static Value makeDrive(const std::string& p) {
    std::string r = driveRoot(p);
    if (r.empty() || !driveInfo(r).exists) { if (kSep == '\\' && isSep(r[0])) noFolder(p); raiseErr(68, "Device unavailable: '" + p + "'"); }
    return Value::object(std::make_shared<DriveObject>(r));
}
// GetDrive takes a drive ("c", "c:", "c:\") or a share ("\\host\share"), not a longer path.
static bool isDriveSpec(const std::string& p) { std::string r = driveRoot(p); return !r.empty() && p.size() <= r.size(); }
static Value getDrive(const std::string& p) {
    if (!isDriveSpec(p)) errBadCall();
    return makeDrive(p);
}
static Value folderDrive(const std::string& full) {                  // its Path has the letter as it was given
    std::string d = path::drive(full);
    if (!d.empty() && !isSep(d.back())) d += kSep;
    return Value::object(std::make_shared<DriveObject>(d));
}
struct DrivesObject : IObject {
    std::string typeName() const override { return "Drives"; }
    bool tryDefault(Interpreter&, Value&) override { errArgCount("Item"); }       // it needs an index
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "");
        if (n == "count") return Value::count(driveRoots().size());
        if (n.empty() || n == "item") {
            const Value k = in.valueOf(need(a, 0, ""));
            if (!k.isString()) errBadCall();
            return makeDrive(k.s());
        }
        errMember(name);
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        for (auto& r : driveRoots()) if (!each(Value::object(std::make_shared<DriveObject>(r)))) break;
        return true;
    }
};

// Native replacement for Scripting.FileSystemObject.
struct FileSystemObject : IObject {
    std::string typeName() const override { return "FileSystemObject"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string n = toLower(name);
        limitArgs(a, n, name, "copyfile3 copyfolder3 movefile2 movefolder2 deletefile2 deletefolder2 buildpath2 createtextfile3 opentextfile4 getstandardstream2");
        auto S = [&](size_t k) { return osPath(needStr(in, a, k, name)); };
        if (n == "fileexists")   return Value::boolean(isFile(S(0)));
        if (n == "folderexists") return Value::boolean(isFolder(S(0)));
        if (n == "getfile")      { std::string p = path::trimmed(S(0)); if (p.empty()) errBadCall(); if (!isFile(p)) noFile(p); return makeItem(p, false); }
        if (n == "getfolder")    { std::string p = S(0); if (p.empty()) errBadCall(); if (!isFolder(p)) noFolder(p); return makeItem(p, true); }
        if (n == "createfolder") return createFolder(S(0));
        if (n == "createtextfile") return Value::object(createTextFile(S(0), optBool(in, a, 1, true), optBool(in, a, 2, false)));
        if (n == "opentextfile")   return Value::object(openTextFile(S(0), optInt(in, a, 1, 1), optBool(in, a, 2, false), optInt(in, a, 3, 0)));
        if (n == "deletefile")   { deleteFiles(S(0), optBool(in, a, 1, false)); return Value::empty(); }
        if (n == "deletefolder") { deleteFolders(S(0), optBool(in, a, 1, false)); return Value::empty(); }
        if (n == "copyfile")     { copyFiles(S(0), S(1), optBool(in, a, 2, true)); return Value::empty(); }
        if (n == "copyfolder")   { copyFolders(S(0), S(1), optBool(in, a, 2, true)); return Value::empty(); }
        if (n == "movefile")     { moveItems(S(0), S(1), false); return Value::empty(); }
        if (n == "movefolder")   { moveItems(S(0), S(1), true); return Value::empty(); }
        if (n == "buildpath")    { std::string p = S(0), q = S(1); return Value::str(q.empty() ? p : path::join(p, q)); }
        if (n == "getfilename")  return Value::str(path::fileName(S(0)));
        if (n == "getbasename")  return Value::str(path::baseName(S(0)));
        if (n == "getextensionname")    return Value::str(path::extension(S(0)));
        if (n == "getparentfoldername") {
            std::string p = path::parent(S(0));
            if (kSep == '\\' && p.size() == 1 && isSep(p[0])) p.clear();      // "/windows" has none
            return Value::str(p);
        }
        if (n == "getdrivename")        return Value::str(path::drive(S(0)));
        if (n == "getabsolutepathname") return Value::str(realPath(path::absolute(S(0))));
        if (n == "getfileversion") {
            std::string p = S(0);
            if (!itemKind(p)) throw AmberError((long)(int32_t)0x80070002, "The system cannot find the file specified: '" + p + "'");
            return Value::str(fileVersion(p));
        }
        if (n == "gettempname") {
            static unsigned seq = (unsigned)std::chrono::system_clock::now().time_since_epoch().count();
            seq = seq * 1103515245u + 12345u;
            char b[24]; std::snprintf(b, sizeof b, "rad%05X.tmp", (seq >> 8) & 0xFFFFFu);
            return Value::str(b);
        }
        if (n == "getspecialfolder") {
            long long k = needInt(in, a, 0, name);
            if (k < 0 || k > 2) errBadCall();
            return makeItem(windowsFolder((int)k), true);
        }
        if (n == "getstandardstream") {
            long long k = needInt(in, a, 0, name);
            if (k < 0 || k > 2) errBadCall();
            return Value::object(std::make_shared<StdStream>((int)k));
        }
        if (n == "driveexists")  { std::string p = S(0); return Value::boolean(isDriveSpec(p) && driveInfo(driveRoot(p)).exists); }
        if (n == "getdrive")     return getDrive(S(0));
        if (n == "drives") { auto d = std::make_shared<DrivesObject>(); return a.empty() ? Value::object(d) : d->get(in, "", a); }
        errMember(name);
    }
};

// ------------------------------------------------------------ Sound
static bool soundPlay(const std::string& file, bool wait);          // platform layer
static void soundStop();
static void soundBeep(int freq, int dur);
struct WavFmt { uint16_t channels = 0; uint32_t rate = 0; uint16_t bits = 0; };

static bool readWavFile(const std::string& path, WavFmt& fmt, std::string& data) {
    std::ifstream f(U8(path), std::ios::binary);
    if (!f) return false;
    char id[4]; uint32_t sz = 0;
    if (!f.read(id, 4) || std::string(id, 4) != "RIFF") return false;
    f.read(reinterpret_cast<char*>(&sz), 4);
    if (!f.read(id, 4) || std::string(id, 4) != "WAVE") return false;
    bool gotFmt = false, gotData = false;
    while (f.read(id, 4) && f.read(reinterpret_cast<char*>(&sz), 4)) {
        std::string chunk(id, 4);
        if (chunk == "fmt ") {
            uint16_t audio = 0, ch = 0, ba = 0, bits = 0; uint32_t rate = 0, br = 0;
            f.read(reinterpret_cast<char*>(&audio), 2);
            f.read(reinterpret_cast<char*>(&ch), 2);
            f.read(reinterpret_cast<char*>(&rate), 4);
            f.read(reinterpret_cast<char*>(&br), 4);
            f.read(reinterpret_cast<char*>(&ba), 2);
            f.read(reinterpret_cast<char*>(&bits), 2);
            fmt.channels = ch; fmt.rate = rate; fmt.bits = bits;
            gotFmt = true;
            if (audio != 1) return false;              // only uncompressed PCM
            if (sz > 16) f.seekg(sz - 16, std::ios::cur);
        } else if (chunk == "data") {
            std::streamoff here = f.tellg(); f.seekg(0, std::ios::end);      // a damaged header must not size the buffer
            uint64_t left = (uint64_t)(f.tellg() - here); f.seekg(here);
            if (sz > left) sz = (uint32_t)left;
            data.resize(sz);
            if (sz) f.read(&data[0], sz);
            gotData = true;
            break;
        } else {
            f.seekg(sz + (sz & 1), std::ios::cur);     // skip unknown chunk (+ pad byte)
        }
    }
    return gotFmt && gotData;
}

// Sound: WAV combining (Create/Append/Duration/Close) is pure file I/O and works
// everywhere; Play/Stop/Beep are Windows-only and delegate to helpers that raise
// on other platforms. (Absorbs the former WavFile object.)
struct SoundObject : IObject {
    std::ofstream out;
    WavFmt fmt;
    uint32_t dataBytes = 0;
    bool haveFmt = false, isOpen = false;
    std::string path;

    ~SoundObject() override { if (isOpen) finalize(); }

    void writeHeader() {
        uint32_t byteRate   = fmt.rate * fmt.channels * (fmt.bits / 8);
        uint16_t blockAlign = (uint16_t)(fmt.channels * (fmt.bits / 8));
        uint32_t chunkSize  = 36 + dataBytes;
        uint16_t audio = 1;  uint32_t sc1 = 16;
        out.seekp(0);
        out.write("RIFF", 4); out.write(reinterpret_cast<char*>(&chunkSize), 4); out.write("WAVE", 4);
        out.write("fmt ", 4); out.write(reinterpret_cast<char*>(&sc1), 4);
        out.write(reinterpret_cast<char*>(&audio), 2);
        out.write(reinterpret_cast<char*>(&fmt.channels), 2);
        out.write(reinterpret_cast<char*>(&fmt.rate), 4);
        out.write(reinterpret_cast<char*>(&byteRate), 4);
        out.write(reinterpret_cast<char*>(&blockAlign), 2);
        out.write(reinterpret_cast<char*>(&fmt.bits), 2);
        out.write("data", 4); out.write(reinterpret_cast<char*>(&dataBytes), 4);
    }
    void finalize() {
        if (!haveFmt) { fmt.channels = 2; fmt.rate = 44100; fmt.bits = 16; }
        writeHeader();
        out.close();
        isOpen = false;
    }

    std::string typeName() const override { return "Sound"; }
    Value get(Interpreter&, const std::string& member, Args& args) override {
        std::string m = toLower(member);
        // ---- WAV combining (cross-platform) ----
        if (m == "create") {
            if (args.empty()) raiseErr(5, "Sound.Create requires a path");
            path = osPath(args[0].toStr());
            out.open(U8(path), std::ios::binary | std::ios::trunc);
            if (!out) raiseErr(76, "Sound.Create: cannot open '" + path + "'");
            char zero[44] = {0};
            out.write(zero, 44);                       // placeholder, patched on Close
            dataBytes = 0; haveFmt = false; isOpen = true;
            return Value::empty();
        }
        if (m == "append" || m == "add") {
            if (!isOpen) raiseErr(5, "Sound: call Create before Append");
            if (args.empty()) raiseErr(5, "Sound.Append requires a path");
            WavFmt f; std::string data;
            if (!readWavFile(osPath(args[0].toStr()), f, data))
                raiseErr(76, "Sound.Append: cannot read PCM WAV '" + args[0].toStr() + "'");
            if (!haveFmt) { fmt = f; haveFmt = true; }
            else if (f.channels != fmt.channels || f.rate != fmt.rate || f.bits != fmt.bits)
                raiseErr(5, "Sound.Append: format mismatch (all files must share channels/sample-rate/bit-depth)");
            if (!data.empty()) out.write(data.data(), (std::streamsize)data.size());
            dataBytes += (uint32_t)data.size();
            return Value::empty();
        }
        if (m == "close") { if (isOpen) finalize(); return Value::empty(); }
        if (m == "duration") {                          // seconds written so far
            double bps = haveFmt ? (double)fmt.rate * fmt.channels * (fmt.bits / 8) : 0.0;
            return Value::number(bps > 0 ? dataBytes / bps : 0.0);
        }
        // ---- Playback (Windows-only; raises 429 elsewhere) ----
        if (m == "play") {
            if (args.empty()) raiseErr(5, "Sound.Play requires a file path");
            bool wait = args.size() > 1 && args[1].toBool();
            return Value::boolean(soundPlay(args[0].toStr(), wait));
        }
        if (m == "stop") { soundStop(); return Value::empty(); }
        if (m == "beep") {
            soundBeep(args.size() > 0 ? (int)args[0].toLong() : 800,
                      args.size() > 1 ? (int)args[1].toLong() : 200);
            return Value::empty();
        }
        errMember(member);
    }
};

// ---- TextWindow --------------------------------------------------------------
// A window with a scrollable output pane on top and an editable input pane below,
// modelled on the Scripting.TextWindow component. It runs on its own thread with
// its own message loop, so it stays responsive while the script is busy and output
// appears as it is written. Unicode throughout, which the console cannot manage.
struct TwOpts {
    std::string title = "Amber", fontName = "Consolas";
    int  width = 720, height = 460, fontSize = 10;
    bool wordWrap = true, showInput = true, echoInput = true;
    bool submitOnEnter = false, visible = true;
};
static void* twOpen(const TwOpts&);
static void  twWrite(void*, const std::string&);
static std::string twGetText(void*);
static void  twSetText(void*, const std::string&);
static void  twClear(void*);
static std::string twGetInput(void*);
static void  twSetInput(void*, const std::string&);
static void  twClearInput(void*);
static bool  twHasInput(void*);
static bool  twReadLine(void*, std::string&);
static bool  twReadAll(void*, std::string&);
static void  twShow(void*, int);
static void  twActivate(void*);
static void  twClose(void*);
static bool  twIsClosed(void*);
static bool  twIsVisible(void*);
static void  twWaitForClose(void*);
static void  twSetTitle(void*, const std::string&);
static void  twSetSize(void*, int, int);
static void  twSetFont(void*, const std::string&, int);
static void  twSetWrap(void*, bool);
static void  twSetShowInput(void*, bool);
static void  twSetEcho(void*, bool);
static void  twSetSubmitEnter(void*, bool);
static bool  twGetFlag(void*, int);
static void  twDestroy(void*);

// ---- Console control backend -------------------------------------------------
// Colour numbers follow cmd.exe's `color` command and the Win32 console attribute
// bits (1=blue, 2=green, 4=red, +8=bright), NOT the ANSI order -- so aBlue is 1
// and aRed is 4. On POSIX the values are translated to ANSI SGR codes. On
// Windows the Win32 console API is used directly rather than VT escapes: it works
// on every Windows version and is still honoured under Windows Terminal (conhost
// translates it), so nothing here depends on cmd.exe surviving.
// Coordinates are 0-based, matching Amber.Arguments and List.
static int g_conFg = -1;          // -1 = the console's own default
static long g_conFgSet = -1, g_conBgSet = -1;   // as the script assigned them
static bool g_conCursorShown = true;
static int g_conBg = -1;
static bool conAttached();                    // is a console/terminal present?
static bool conOwnsWindow();                  // console dies when this process exits
static bool conCanReadKeys();                 // stdin is a real console/terminal
static void conApplyColors();                 // push g_conFg/g_conBg to the console
static void conResetColors();
static void conCls();
static void conClearLine();
static void conMoveTo(int x, int y);
static bool conGetCursor(int& x, int& y);
static void conGetSize(int& cols, int& rows);
static void conShowCursor(bool visible);
static void conSetTitle(const std::string& t);
static std::string conGetTitle();
static std::string conReadKey(bool fresh);    // blocks for one key; fresh: ignore keys pressed earlier

// Shared key-name table: ReadKey returns exactly the names Keyboard.Send accepts,
// so a key can be read and replayed ({UP}, {ENTER}, ^a for Ctrl+A, ...).
static std::string conCtrlName(unsigned char c) {
    return std::string("^") + (char)('a' + (c - 1));
}
static std::string conFnName(int n) {
    return "{F" + std::to_string(n) + "}";
}

struct TextWindowObject : IObject {
    void*   h = nullptr;          // the live window, created on first use
    TwOpts  o;                    // settings, applied when it is created
    ~TextWindowObject() override { if (h) twDestroy(h); }
    std::string typeName() const override { return "TextWindow"; }

    // The window appears on the first write, as the reference component does.
    void* win() {
        if (!h) { h = twOpen(o); if (!h) raiseErr(429, "TextWindow could not be created"); }
        return h;
    }
    static std::string joinArgs(Interpreter& in, Args& a) {
        std::string t;
        for (size_t i = 0; i < a.size(); ++i) t += plainText(in, a[i]);
        return t;
    }

    Value get(Interpreter& in, const std::string& member, Args& args) override {
        std::string m = toLower(member);
        if (m.empty() || m == "text") {                       // Text is the default member
            if (!args.empty()) { twWrite(win(), joinArgs(in, args)); return Value::empty(); }
            return Value::str(h ? twGetText(h) : std::string());
        }
        if (m == "write")     { twWrite(win(), joinArgs(in, args)); return Value::empty(); }
        if (m == "writeline") { twWrite(win(), joinArgs(in, args) + "\r\n"); return Value::empty(); }
        if (m == "clear")     { if (h) twClear(h); return Value::empty(); }
        if (m == "readline" || m == "readall") {
            std::string out;
            bool ok = (m == "readline") ? twReadLine(win(), out) : twReadAll(win(), out);
            if (!ok) raiseErr(500, "The TextWindow was closed while waiting for input");
            return Value::str(out);
        }
        if (m == "prompt") {
            twWrite(win(), joinArgs(in, args));
            std::string out;
            if (!twReadLine(h, out)) raiseErr(500, "The TextWindow was closed while waiting for input");
            return Value::str(out);
        }
        if (m == "inputtext")   return Value::str(h ? twGetInput(h) : std::string());
        if (m == "clearinput")  { if (h) twClearInput(h); return Value::empty(); }
        if (m == "hasinput")    return Value::boolean(h && twHasInput(h));
        if (m == "show")        { twShow(win(), 5); o.visible = true;  return Value::empty(); }
        if (m == "hide")        { if (h) twShow(h, 0); o.visible = false; return Value::empty(); }
        if (m == "close")       { if (h) twClose(h); return Value::empty(); }
        if (m == "activate")    { twActivate(win()); return Value::empty(); }
        if (m == "waitforclose"){ if (h) twWaitForClose(h); return Value::empty(); }
        if (m == "visible")     return Value::boolean(h ? twIsVisible(h) : o.visible);
        if (m == "isclosed")    return Value::boolean(h && twIsClosed(h));
        if (m == "title")       return Value::str(o.title);
        if (m == "width")       return Value::integer((int32_t)o.width);
        if (m == "height")      return Value::integer((int32_t)o.height);
        if (m == "fontname")    return Value::str(o.fontName);
        if (m == "fontsize")    return Value::integer((int32_t)o.fontSize);
        if (m == "wordwrap")    return Value::boolean(h ? twGetFlag(h, 0) : o.wordWrap);
        if (m == "showinput")   return Value::boolean(h ? twGetFlag(h, 1) : o.showInput);
        if (m == "echoinput")   return Value::boolean(h ? twGetFlag(h, 2) : o.echoInput);
        if (m == "submitonenter") return Value::boolean(h ? twGetFlag(h, 3) : o.submitOnEnter);
        errMember(member);
    }

    void set(Interpreter& in, const std::string& member, Args& args,
             const Value& val, bool isSet) override {
        (void)args; (void)isSet;
        std::string m = toLower(member);
        if (m == "text")      { twSetText(win(), plainText(in, val)); return; }
        if (m == "inputtext") { twSetInput(win(), plainText(in, val)); return; }
        if (m == "title")     { o.title = plainText(in, val); if (h) twSetTitle(h, o.title); return; }
        if (m == "width")     { o.width  = (int)val.toI64(); if (h) twSetSize(h, o.width, o.height); return; }
        if (m == "height")    { o.height = (int)val.toI64(); if (h) twSetSize(h, o.width, o.height); return; }
        if (m == "fontname")  { o.fontName = plainText(in, val); if (h) twSetFont(h, o.fontName, o.fontSize); return; }
        if (m == "fontsize")  { o.fontSize = (int)val.toI64(); if (h) twSetFont(h, o.fontName, o.fontSize); return; }
        if (m == "wordwrap")  { o.wordWrap = val.toBool(); if (h) twSetWrap(h, o.wordWrap); return; }
        if (m == "showinput") { o.showInput = val.toBool(); if (h) twSetShowInput(h, o.showInput); return; }
        if (m == "echoinput") { o.echoInput = val.toBool(); if (h) twSetEcho(h, o.echoInput); return; }
        if (m == "submitonenter") { o.submitOnEnter = val.toBool(); if (h) twSetSubmitEnter(h, o.submitOnEnter); return; }
        if (m == "visible")   { o.visible = val.toBool(); if (h) twShow(h, o.visible ? 5 : 0); return; }
        errMember(member);
    }
};

// ---- Console object (cross-platform) ----------------------------------------
// A deliberate extension: VBScript has no console-control API at all, which is
// exactly why batch scripts shell out to `color` and `cls`.
struct ConsoleObject : IObject {
    std::string typeName() const override { return "Console"; }

    // A colour is a console number (0-15, -1 for the default) or an RGB value.
    // The constants aRed, aBlue, ... hold the RGB values their VBScript
    // counterparts have; they map to the console colours of the same name.
    static int colour(const Value& v) {
        if (v.isEmpty()) return -1;
        long long c = v.toI64();
        if (c >= -1 && c <= 15) return (int)c;
        if (c < 0 || c > 0xFFFFFF) errBadCall();
        static const struct { long rgb; int n; } named[] = {
            {0x0000FF, 4}, {0x00FF00, 2}, {0xFF0000, 1}, {0xFFFF00, 3}, {0xFF00FF, 5}, {0x00FFFF, 6}, {0xFFFFFF, 7}};
        for (auto& q : named) if (q.rgb == c) return q.n;
        static const unsigned char pal[16][3] = {                    // red, green, blue
            {0,0,0},{0,0,128},{0,128,0},{0,128,128},{128,0,0},{128,0,128},{128,128,0},{192,192,192},
            {128,128,128},{0,0,255},{0,255,0},{0,255,255},{255,0,0},{255,0,255},{255,255,0},{255,255,255}};
        int best = 0; long bestD = LONG_MAX;
        for (int k = 0; k < 16; ++k) {
            long dr = (long)(c & 255) - pal[k][0], dg = (long)(c >> 8 & 255) - pal[k][1], db = (long)(c >> 16 & 255) - pal[k][2];
            long d = dr * dr + dg * dg + db * db;
            if (d < bestD) { bestD = d; best = k; }
        }
        return best;
    }
    // Write with optional one-shot colours that are put back afterwards.
    static void writeSpan(const std::string& s, Args& a) {
        int savedFg = g_conFg, savedBg = g_conBg;
        bool fg = a.has(1) && !a[1].isEmpty(), bg = a.has(2) && !a[2].isEmpty();
        if (fg) g_conFg = colour(a[1]);
        if (bg) g_conBg = colour(a[2]);
        if (fg || bg) conApplyColors();
        outWrite(1, s);
        if (fg || bg) { g_conFg = savedFg; g_conBg = savedBg; conApplyColors(); }
    }
    // Wait for a keypress. Skipped when there is no interactive console, so a
    // piped or redirected run can never hang.
    static void waitKey(Interpreter& in, Args& a) {
        if (!conCanReadKeys()) return;
        outWrite(1, a.has(0) && !a[0].isEmpty() ? plainText(in, a[0]) : std::string("Press any key to continue . . . "));
        conReadKey(true);
        outWrite(1, kEol);
    }

    Value get(Interpreter& in, const std::string& member, Args& args) override {
        std::string m = toLower(member);
        // ---- colour ----
        if (m == "foreground")   return Value::integer((int32_t)g_conFgSet);
        if (m == "background")   return Value::integer((int32_t)g_conBgSet);
        if (m == "reset")        { conResetColors(); g_conFgSet = g_conBgSet = -1; return Value::empty(); }
        if (m == "write" || m == "writeline") {
            std::string s = args.has(0) ? plainText(in, args[0]) : std::string();
            writeSpan(s, args);
            if (m == "writeline") outWrite(1, kEol);
            return Value::empty();
        }
        // ---- screen ----
        if (m == "cls")          { conCls(); return Value::empty(); }
        if (m == "clearline")    { conClearLine(); return Value::empty(); }
        if (m == "width" || m == "height") { int c = 0, r = 0; conGetSize(c, r); return Value::integer(m == "width" ? c : r); }
        // ---- cursor ----
        if (m == "moveto") { long long x = needInt(in, args, 0, member), y = needInt(in, args, 1, member); conMoveTo((int)x, (int)y); return Value::empty(); }
        if (m == "cursorx" || m == "cursory") {
            int x = 0, y = 0;
            if (!conGetCursor(x, y)) return Value::integer(-1);
            return Value::integer(m == "cursorx" ? x : y);
        }
        if (m == "cursorvisible") return Value::boolean(g_conCursorShown);
        // ---- window ----
        if (m == "title")        return Value::str(conGetTitle());
        if (m == "attached")     return Value::boolean(conAttached());
        // ---- input ----
        if (m == "readkey")      return Value::str(conCanReadKeys() ? conReadKey(false) : std::string());
        if (m == "pause")        { waitKey(in, args); return Value::empty(); }
        if (m == "keepopen")     { if (conOwnsWindow()) waitKey(in, args); return Value::empty(); }
        errMember(member);
    }

    void set(Interpreter& in, const std::string& member, Args&, const Value& val, bool) override {
        std::string m = toLower(member);
        if (m == "foreground")    { g_conFg = colour(val); g_conFgSet = val.isEmpty() ? -1 : val.toLong(); conApplyColors(); return; }
        if (m == "background")    { g_conBg = colour(val); g_conBgSet = val.isEmpty() ? -1 : val.toLong(); conApplyColors(); return; }
        if (m == "cursorvisible") { g_conCursorShown = val.toBool(); conShowCursor(g_conCursorShown); return; }
        if (m == "title")         { conSetTitle(plainText(in, val)); return; }
        if (m == "cursorx" || m == "cursory") {
            int x = 0, y = 0; conGetCursor(x, y);
            if (m == "cursorx") x = (int)val.toI64(); else y = (int)val.toI64();
            conMoveTo(x, y);
            return;
        }
        errMember(member);
    }
};

static ObjectPtr makeMouseObj();
static ObjectPtr makeScreenObj();
static ObjectPtr makeKeyboardObj();
static ObjectPtr makeClipboardObj();

// ================================================================ CONSTANTS
void Interpreter::setupConstants() {
    auto C = [this](const char* name, Value v) { Sym* y = symbol(name); y->hasConst = true; y->bconst = std::move(v); };
    static const struct { const char* name; long v; } ints[] = {
        // colours: VBScript's RGB values
        {"aBlack",0x000000},{"aRed",0x0000FF},{"aGreen",0x00FF00},{"aYellow",0x00FFFF},{"aBlue",0xFF0000},
        {"aMagenta",0xFF00FF},{"aCyan",0xFFFF00},{"aWhite",0xFFFFFF},
        // the console's own colours beyond those eight
        {"aGray",8},{"aBrightBlue",9},{"aBrightGreen",10},{"aBrightCyan",11},{"aBrightRed",12},
        {"aBrightMagenta",13},{"aBrightYellow",14},{"aBrightWhite",15},
        {"aBinaryCompare",0},{"aTextCompare",1},{"aDatabaseCompare",2},
        {"aSunday",1},{"aMonday",2},{"aTuesday",3},{"aWednesday",4},{"aThursday",5},{"aFriday",6},{"aSaturday",7},
        {"aUseSystem",0},{"aUseSystemDayOfWeek",0},{"aFirstJan1",1},{"aFirstFourDays",2},{"aFirstFullWeek",3},
        {"aGeneralDate",0},{"aLongDate",1},{"aShortDate",2},{"aLongTime",3},{"aShortTime",4},
        {"aOKOnly",0},{"aOKCancel",1},{"aAbortRetryIgnore",2},{"aYesNoCancel",3},{"aYesNo",4},{"aRetryCancel",5},
        {"aCritical",16},{"aQuestion",32},{"aExclamation",48},{"aInformation",64},
        {"aDefaultButton1",0},{"aDefaultButton2",256},{"aDefaultButton3",512},{"aDefaultButton4",768},
        {"aApplicationModal",0},{"aSystemModal",4096},{"aMsgBoxHelpButton",16384},{"aMsgBoxSetForeground",65536},
        {"aMsgBoxRight",524288},{"aMsgBoxRtlReading",1048576},
        {"aOK",1},{"aCancel",2},{"aAbort",3},{"aRetry",4},{"aIgnore",5},{"aYes",6},{"aNo",7},
        {"aUseDefault",-2},{"aTrue",-1},{"aFalse",0},
        {"aEmpty",0},{"aNull",1},{"aInteger",2},{"aLong",3},{"aSingle",4},{"aDouble",5},{"aCurrency",6},{"aDate",7},
        {"aString",8},{"aObject",9},{"aError",10},{"aBoolean",11},{"aVariant",12},{"aDataObject",13},{"aDecimal",14},
        {"aByte",17},{"aLongLong",20},{"aArray",8192},
        {"aObjectError",-2147221504L},
    };
    size_t colours = 8;                                            // those are Longs, whatever their value
    for (auto& k : ints) { C(k.name, colours || k.v == 16384 ? Value::integer((int32_t)k.v) : intLadder(k.v, true)); if (colours) --colours; }
    static const struct { const char* name; const char* v; } strs[] = {
        {"aCr","\r"},{"aLf","\n"},{"aCrLf","\r\n"},{"aNewLine","\r\n"},{"aTab","\t"},{"aBack","\b"},
        {"aFormFeed","\f"},{"aVerticalTab","\v"},{"aNullString",""},
    };
    for (auto& k : strs) C(k.name, Value::str(k.v));
    C("aNullChar", Value::str(std::string(1, '\0')));
}

// ================================================================ BUILT-INS
static int textCompare(const std::string& a, const std::string& b);           // aTextCompare, platform layer
static Value loadPicture(const std::string& path);

namespace fn {
    // Shared argument handling.
    // What DateValue and TimeValue get: a text, or a number that is a date. (VBScript reads
    // the digits of a number as text, which makes 0.5 five past twelve and 5 an error.)
    static double dateText(const Value& v) {
        double d;
        if (v.isNull()) errNull();
        if (!v.isString()) return toDateSerial(v);
        if (const int e = osParseDate(v.s(), false, d)) { if (e == 6) errOverflow(); errMismatch(); }
        return d;
    }
    // The value of an object, or the object itself when it has none.
    static Value ask(Interpreter& in, const Value& v) {
        if (!v.isObject()) return v;
        Interpreter::Asking quietly(in);
        try { Value d = in.defaultOf(v); return d.isObject() ? v : d; } catch (AmberError&) { return v; }
    }
    static size_t count(const Value& v) { long long n = v.toI64(); if (n < 0) errBadCall(); if (n > INT32_MAX) errOverflow(); return (size_t)n; }
    static int compareMode(Args& a, size_t k) {
        if (!a.has(k)) return 0;
        long long m = a[k].toI64();
        if (m != 0 && m != 1) errBadCall();
        return (int)m;
    }
    static const std::string& text(const Value& v, std::string& hold) { if (v.isString()) return v.s(); hold = v.toStr(); return hold; }
    // The text of argument k together with its position cache.
    struct Str {
        std::shared_ptr<void> keep; StrBox* bx;
        explicit Str(const Value& v) {
            if (v.isString()) { keep = v.ref; bx = v.box(); }
            else { auto p = std::make_shared<StrBox>(v.toStr()); keep = p; bx = p.get(); }
        }
        size_t len() const { return bx->length(); }
        const std::string& s() const { return bx->s; }
        std::string sub(size_t from, size_t n) const {               // in UTF-16 units
            if (n == 0) return std::string();
            bool half1 = false, half2 = false;
            size_t a = bx->byteOf(from, &half1), b = bx->byteOf(from + n, &half2);
            if (!half1 && !half2) return bx->s.substr(a, b - a);
            // An emoji cut in two: each half is kept, and joins up again later.
            auto cp = [&](size_t at) { return utf8Next(bx->s, at) - 0x10000; };
            std::string out;
            if (half1) { utf8Append(out, 0xDC00 + (cp(a) & 0x3FF)); a += 4; }
            out.append(bx->s, a, b - a);
            if (half2) utf8Append(out, 0xD800 + (cp(b) >> 10));
            return out;
        }
    };
    static Value left(const Value& v, long long n) { Str t(v); return Value::str(t.sub(0, (size_t)n)); }
    static Value right(const Value& v, long long n) { Str t(v); size_t L = t.len(); return (size_t)n >= L ? Value::str(t.s()) : Value::str(t.sub(L - (size_t)n, (size_t)n)); }
    static Value mid(const Value& v, long long st, bool has, long long n) {
        Str t(v); size_t L = t.len();
        if ((size_t)st > L) return Value::str("");
        size_t from = (size_t)st - 1;
        return Value::str(t.sub(from, has ? std::min((size_t)n, L - from) : L - from));
    }
    // aTextCompare when searching: capital or not makes no difference, and the characters
    // that join ae, oe, ss or th are the same as those two letters, or as one of them.
    // The latter only where the locale has a Western, Turkish or Central European code
    // page with that character in it. All as VBScript does it.
    static const char* twoLetters(unsigned long c) {
        const unsigned cp = g_loc.codePage; const bool west = cp == 1252, wide = west || cp == 1254;
        switch (c) {
            case 0xDF:               return wide || cp == 1250 ? "ss" : nullptr;
            case 0xC6: case 0xE6:    return wide ? "ae" : nullptr;
            case 0x152: case 0x153:  return wide ? "oe" : nullptr;
            case 0xDE: case 0xFE:    return west ? "th" : nullptr;
            default:                 return nullptr;
        }
    }
    struct Folded {
        std::string s;
        std::vector<size_t> at;                                      // the place in the text of every byte of s; empty: the same place
        explicit Folded(const std::string& t) {
            if (isPlainAscii(t.data(), t.size())) { s = foldCase(t, false); return; }
            for (size_t i = 0; i < t.size(); ) {
                const size_t from = i; const unsigned long c = utf8Next(t, i);
                if (const char* two = twoLetters(c)) s += two; else utf8Append(s, foldCp(c, false));
                at.resize(s.size(), from);
            }
            at.push_back(t.size());
        }
        // The first match that starts at or after place `from`, and where it ends. A `whole`
        // one has no character in it for only one of its two letters.
        size_t find(const std::string& what, size_t from, size_t& end, bool whole = false) const {
            size_t p = at.empty() ? from : (size_t)(std::lower_bound(at.begin(), at.end(), from) - at.begin());
            while (true) {
                p = s.find(what, p);
                if (p == std::string::npos) return p;
                end = p + what.size();
                if (at.empty()) return p;
                if (!whole || ((p == 0 || at[p] != at[p - 1]) && at[end] != at[end - 1])) break;
                ++p;
            }
            while (at[end] == at[end - 1]) ++end;
            end = at[end];
            return at[p];
        }
        // The last match that starts at or before place `from`.
        size_t rfind(const std::string& what, size_t from) const {
            const size_t p = s.rfind(what, at.empty() ? from : (size_t)(std::upper_bound(at.begin(), at.end(), from) - at.begin()) - 1);
            return p == std::string::npos || at.empty() ? p : at[p];
        }
    };
    // InStr on UTF-16 positions; 0 when there is no match.
    static int32_t instr(size_t start, const Value& a, const Value& b, int mode) {
        Str x(a), y(b);
        size_t L = x.len();
        if (L == 0 || start > L) return 0;
        if (y.s().empty()) return (int32_t)start;
        size_t from = x.bx->byteOf(start - 1), end;
        size_t p = mode ? Folded(x.s()).find(Folded(y.s()).s, from, end) : x.s().find(y.s(), from);
        return p == std::string::npos ? 0 : (int32_t)x.bx->unitOf(p) + 1;
    }
    // Binary data read through COM can be taken apart with LenB, LeftB, RightB,
    // MidB, InStrB and AscB; the pieces are binary data again.
    static bool isBytes(const Value& v) { return v.isArray() && v.arrRaw()->bytes; }
    static size_t byteCount(const Value& v) { return v.arrRaw()->size(0); }
    static Value midBytes(const Value& v, size_t st, bool has, size_t n) {
        const ArrayData& src = *v.arrRaw(); const size_t len = src.size(0);
        auto ad = std::make_shared<ArrayData>(); ad->bytes = ad->packed = true;
        size_t take = st > len ? 0 : std::min(has ? n : len, len - st + 1);
        if (src.packed) ad->raw = src.raw.substr(st > len ? len : st - 1, take);
        else for (size_t k = 0; k < take; ++k) ad->raw += (char)src.data[st - 1 + k].toI64();
        ad->uppers = {(int)take - 1};
        return Value::array(ad);
    }
    static int32_t findBytes(const Value& in, const Value& what, size_t start) {       // a text counts as its UTF-16 bytes
        std::string h = in.arrRaw()->byteString(), n;
        if (isBytes(what)) n = what.arrRaw()->byteString();
        else for (char16_t c : toUtf16(what.toStr())) { n += (char)(c & 0xFF); n += (char)(c >> 8); }
        size_t at = start > h.size() ? std::string::npos : h.find(n, start - 1);
        return at == std::string::npos ? 0 : (int32_t)at + 1;
    }
    // Two characters count as a space here: the ordinary one and the wide one of East Asia.
    static std::string trim(const std::string& s, bool left, bool right) {
        static const char wide[] = "\xE3\x80\x80";
        size_t b = 0, e = s.size();
        while (left) { if (b < e && s[b] == ' ') ++b; else if (e - b >= 3 && s.compare(b, 3, wide) == 0) b += 3; else break; }
        while (right) { if (e > b && s[e - 1] == ' ') --e; else if (e - b >= 3 && s.compare(e - 3, 3, wide) == 0) e -= 3; else break; }
        return s.substr(b, e - b);
    }

    static Value replace(Args& a) {
        std::string h1, h2;
        const std::string& find = text(a[1], h1); const std::string& rep = text(a[2], h2);
        Str src(a[0]);
        long long start = a.has(3) ? a[3].toI64() : 1, cnt = a.has(4) ? a[4].toI64() : -1;
        int mode = compareMode(a, 5);
        if (start < 1 || cnt < -1) errBadCall();
        if ((size_t)start > src.len()) return Value::str("");
        size_t pos = src.bx->byteOf((size_t)start - 1);
        const std::string& s = src.s();
        if (find.empty() || cnt == 0) return Value::str(s.substr(pos));
        const Folded hay(mode ? s : std::string()), what(mode ? find : std::string());
        std::string out;
        for (long long done = 0; cnt < 0 || done < cnt; ++done) {
            size_t end = 0, f = mode ? hay.find(what.s, pos, end, true) : s.find(find, pos);
            if (f == std::string::npos) break;
            out.append(s, pos, f - pos); out += rep;
            pos = mode ? end : f + find.size();
        }
        out.append(s, pos, std::string::npos);
        return Value::str(std::move(out));
    }
    static Value split(Args& a) {
        std::string h0, h1;
        const std::string& s = text(a[0], h0);
        const std::string delim = a.has(1) ? text(a[1], h1) : std::string(" ");
        long long cnt = a.has(2) ? a[2].toI64() : -1;
        int mode = compareMode(a, 3);
        if (cnt < -1) errBadCall();
        std::vector<Value> parts;
        if (s.empty() || cnt == 0) return makeArray(parts);
        if (delim.empty()) { parts.push_back(Value::str(s)); return makeArray(std::move(parts)); }
        const Folded hay(mode ? s : std::string()), what(mode ? delim : std::string());
        size_t pos = 0, end = 0, f;
        while ((cnt < 0 || (long long)parts.size() < cnt - 1) && (f = mode ? hay.find(what.s, pos, end, true) : s.find(delim, pos)) != std::string::npos) {
            parts.push_back(Value::str(s.substr(pos, f - pos)));
            pos = mode ? end : f + delim.size();
        }
        parts.push_back(Value::str(s.substr(pos)));
        return makeArray(std::move(parts));
    }
    static const ArrayData& array(const Value& v) { if (!v.isArray()) errMismatch(); return *v.arr(); }

    // ---- conversions ----
    // "&HFFFF" is a bit pattern: CInt gives -1, CLng 65535.
    static bool radix16(const Value& v, long long& out) {
        unsigned long long u; bool big;
        if (!v.isString() || !parseRadix(v.s(), u, big) || big || u < 0x8000 || u > 0xFFFF) return false;
        out = (int16_t)(uint16_t)u;
        return true;
    }
    static long long toRange(const Value& v, long long lo, long long hi) {
        double d = v.isIntish() || v.type == Value::Type::Currency ? 0 : v.toDouble();
        if (std::fabs(d) > 9.2e18) errOverflow();
        long long n = v.toI64();
        if (n < lo || n > hi) errOverflow();
        return n;
    }
    static Value toCurrency(const Value& v) {
        if (v.type == Value::Type::Currency) return v;
        long long r;
        if (v.isIntish()) { if (ops::mulOvf(v.toI64(), 10000, r)) errOverflow(); return Value::currency(r); }
        const double d = v.toDouble();
        if (v.isString() && (digitsToAmount(v.s(), r) || osParseCurrency(v.s(), r))) return Value::currency(r);      // its own digits, not the nearest Double
        if (!toAmount(d, r)) errOverflow();
        return Value::currency(r);
    }
    static Value toLongLong(const Value& v) {
        if (v.isString()) {                                          // exact digits, beyond what a Double holds
            const std::string& s = v.s();
            size_t a = 0, z = s.size();
            while (a < z && isSpaceC(s[a])) ++a;
            while (z > a && isSpaceC(s[z - 1])) --z;
            bool neg = a < z && s[a] == '-';
            size_t i = a + (a < z && (s[a] == '-' || s[a] == '+') ? 1 : 0), d0 = i;
            unsigned long long n = 0; bool over = false;
            for (; i < z && isDigitC(s[i]); ++i) { unsigned d = (unsigned)(s[i] - '0'); if (n > (ULLONG_MAX - d) / 10) over = true; else n = n * 10 + d; }
            if (i == z && i > d0) {
                if (over || n > (neg ? 9223372036854775808ULL : 9223372036854775807ULL)) errOverflow();
                return Value::big(neg ? (long long)(0ULL - n) : (long long)n);
            }
            unsigned long long hx; bool big;
            if (parseRadix(s, hx, big)) { if (big) errOverflow(); return Value::big((long long)hx); }
        }
        return Value::big(v.toI64());
    }
    // Int and Fix keep the subtype of a number.
    static Value whole(const Value& v, bool fix) {
        auto cut = [&](double d) { return fix ? std::trunc(d) : std::floor(d); };
        switch (v.type) {
            case Value::Type::Null: case Value::Type::Int: case Value::Type::Int64: return v;
            case Value::Type::Empty:  return Value::int16(0);
            case Value::Type::Bool:   return Value::int16(v.b ? -1 : 0);
            case Value::Type::Date:   return Value::date(cut(v.d));
            case Value::Type::Double: return v.single ? Value::sng(cut(v.d)) : Value::number(cut(v.d));
            case Value::Type::Currency: {
                long long q = v.i64 / 10000;
                if (!fix && v.i64 % 10000 < 0) --q;
                return Value::currency(q * 10000);
            }
            default: return Value::number(cut(v.toDouble()));
        }
    }
    // A whole number to a multiple of 10^k, halfway to even.
    static long long roundAt(long long v, long long k) {
        if (k > 18) return 0;
        long long p = 1; for (; k > 0; --k) p *= 10;
        long long q = v / p, r = std::llabs(v % p) * 2;
        if (r > p || (r == p && (q & 1))) q += v < 0 ? -1 : 1;
        if (ops::mulOvf(q, p, r)) errOverflow();
        return r;
    }
    // Digits below zero round to tens, hundreds and so on; VBScript has an error 5 there.
    static Value round(const Value& v, long long digits) {
        if (digits < -16 || digits > 16) errBadCall();
        switch (v.type) {
            case Value::Type::Int: case Value::Type::Int64: return digits >= 0 ? v : intLadder(roundAt(v.toI64(), -digits), v.isNarrowInt());
            case Value::Type::Empty: return Value::int16(0);
            case Value::Type::Bool:  return Value::int16(v.b ? -1 : 0);
            case Value::Type::Currency: return digits >= 4 ? v : Value::currency(roundAt(v.i64, 4 - digits));
            default: break;
        }
        const double d = v.toDouble();
        double f = 1; for (long long k = std::llabs(digits); k > 0; --k) f *= 10;
        const double x = d * f, r = digits < 0 ? roundHalfEven(d / f) * f : std::floor(d) == d || !std::isfinite(x) ? d : roundHalfEven(x) / f;
        if (v.type == Value::Type::Double && v.single) return Value::sng(r);
        return v.isDate() ? Value::date(r) : Value::number(r);
    }
    static Value abs(const Value& v) {
        switch (v.type) {
            case Value::Type::Null:  return v;
            case Value::Type::Empty: return Value::int16(0);
            case Value::Type::Bool:  return Value::int16(v.b ? 1 : 0);
            case Value::Type::Int:   if (v.i >= 0) return v; return ops::neg(v);
            case Value::Type::Int64: if (v.i64 >= 0) return v; return v.i64 == LLONG_MIN ? ops::neg(v) : Value::big(-v.i64);
            case Value::Type::Currency: return v.i64 >= 0 ? v : ops::neg(v);
            case Value::Type::Date:  return Value::date(std::fabs(v.d));
            case Value::Type::Double: return v.single ? Value::sng(std::fabs(v.d)) : Value::number(std::fabs(v.d));
            default: return Value::number(std::fabs(v.toDouble()));
        }
    }
    // The bits Hex and Oct show: as wide as the value's own type.
    static unsigned long long bits(const Value& v) {
        long long n = v.toI64();
        if (v.type == Value::Type::Bool) return (uint16_t)n;
        if (v.type == Value::Type::Int) return v.isub == Value::ISub::Byte ? (uint8_t)n : v.isub == Value::ISub::Integer ? (uint16_t)n : (uint32_t)n;
        if (v.type != Value::Type::Int64 && n >= INT32_MIN && n <= INT32_MAX) return (uint32_t)(int32_t)n;
        return (unsigned long long)n;
    }
    // ---- random numbers: VBScript's own generator, so Randomize 1 repeats the same series ----
    static uint32_t rndSeed = 0x50000;
    static Value rnd(double arg) {
        if (arg != 0) {
            if (arg < 0) { float f = (float)arg; uint32_t u; std::memcpy(&u, &f, 4); rndSeed = (u + (u >> 24)) & 0xFFFFFF; }
            rndSeed = (uint32_t)(((uint64_t)rndSeed * 0x43FD43FDULL + 0xC39EC3ULL) & 0xFFFFFFULL);
        }
        return Value::sng((double)rndSeed / 16777216.0);
    }
    static void randomize(uint32_t hi) { rndSeed = (rndSeed & 0xFF0000FFu) | (((hi & 0xFFFF) ^ (hi >> 16)) << 8); }
    static double timer() { LocalNow n = localNow(); return n.h * 3600.0 + n.mi * 60.0 + n.se + n.frac; }

    // ---- dates ----
    static DateParts parts(const Value& v) { return dateParts(toDateSerial(v)); }
    static void split(const Value& v, long& day, long& secs) { splitSerial(toDateSerial(v), day, secs); }
    static Value datePiece(Args& a, int DateParts::*m) {
        if (a[0].isNull()) return Value::null();
        return Value::int16((int16_t)(parts(a[0]).*m));
    }
    static Value addMonths(const Value& v, long long months) {
        double ser = toDateSerial(v); DateParts p = dateParts(ser);
        long long m = (long long)p.y * 12 + (p.mo - 1) + months;
        long long y = m >= 0 ? m / 12 : -1; int mo = (int)(m - y * 12) + 1;
        if (y < 100 || y > 9999) errBadCall();
        int d = std::min(p.d, daysInMonth((int)y, mo));              // 31 January + 1 month = 28 or 29 February
        return Value::date(makeSerial((int)y, mo, d, p.h * 3600L + p.mi * 60L + p.se));
    }
    static Value dateAdd(Args& a) {
        if (a[2].isNull()) return Value::null();
        std::string iv = toLower(a[0].toStr());
        const double num = a[1].toDouble();
        if (!(std::fabs(num) < 1e12)) errOverflow();
        const long long n = (long long)num;                          // 1.9 days are one day
        if (iv == "yyyy") return addMonths(a[2], n * 12);
        if (iv == "q")    return addMonths(a[2], n * 3);
        if (iv == "m")    return addMonths(a[2], n);
        long long unit = (iv == "d" || iv == "y" || iv == "w") ? 86400 : iv == "ww" ? 604800 : iv == "h" ? 3600 : iv == "n" ? 60 : iv == "s" ? 1 : 0;
        if (!unit) errBadCall();
        long day, secs; split(a[2], day, secs);
        long long t = (long long)day * 86400 + secs + n * unit;
        long long q = t / 86400, r = t % 86400;
        if (r < 0) { r += 86400; --q; }
        if (q < (long long)kMinDate || q >= (long long)kMaxDate) errBadCall();
        return Value::date(joinDate((long)q, timeFrac((long)r)));
    }
    static Value dateDiff(Args& a) {
        if (a[1].isNull() || a[2].isNull()) return Value::null();
        std::string iv = toLower(a[0].toStr());
        int fd = a.has(3) ? normFirstDay(a[3].toI64()) : 1;
        if (a.has(4)) { long long fw = a[4].toI64(); if (fw < 0 || fw > 3) errBadCall(); }
        long d1, s1, d2, s2; split(a[1], d1, s1); split(a[2], d2, s2);
        long long r;
        // Every interval counts the boundaries crossed: 10:59 to 11:01 is one hour.
        // Before 1900 the clock counts back from zero, so there it rounds the other way.
        auto clock = [&](long long u) { return ((long long)d2 * 86400 + s2) / u - ((long long)d1 * 86400 + s1) / u; };
        if (iv == "d" || iv == "y") r = (long long)d2 - d1;
        else if (iv == "w")  r = ((long long)d2 - d1) / 7;
        else if (iv == "ww") r = ((long long)(d2 - weekdayFrom(d2, fd)) - (d1 - weekdayFrom(d1, fd))) / 7;
        else if (iv == "h")  r = clock(3600);
        else if (iv == "n")  r = clock(60);
        else if (iv == "s")  r = clock(1);
        else {
            DateParts p = parts(a[1]), q = parts(a[2]);
            if (iv == "yyyy")   r = q.y - p.y;
            else if (iv == "q") r = (q.y * 4LL + (q.mo - 1) / 3) - (p.y * 4LL + (p.mo - 1) / 3);
            else if (iv == "m") r = (q.y * 12LL + q.mo) - (p.y * 12LL + p.mo);
            else errBadCall();
        }
        return r < INT32_MIN || r > INT32_MAX ? Value::number((double)r) : Value::integer((int32_t)r);
    }
    static Value datePart(Args& a) {
        if (a[1].isNull()) return Value::null();
        std::string iv = toLower(a[0].toStr());
        int fd = a.has(2) ? normFirstDay(a[2].toI64()) : 1;
        long long fw = a.has(3) ? a[3].toI64() : 1;
        if (fw < 0 || fw > 3) errBadCall();
        if (fw == 0) fw = g_loc.firstWeek;
        long day, secs; split(a[1], day, secs);
        DateParts p = parts(a[1]);
        int r;
        if (iv == "yyyy")    r = p.y;
        else if (iv == "q")  r = (p.mo - 1) / 3 + 1;
        else if (iv == "m")  r = p.mo;
        else if (iv == "y")  r = (int)(day - dayNumber(p.y, 1, 1)) + 1;
        else if (iv == "d")  r = p.d;
        else if (iv == "w")  r = weekdayFrom(day, fd);
        else if (iv == "ww") r = weekOfYear(day, fd, (int)fw);
        else if (iv == "h")  r = p.h;
        else if (iv == "n")  r = p.mi;
        else if (iv == "s")  r = p.se;
        else errBadCall();
        return Value::int16((int16_t)r);
    }
    // FormatNumber, FormatCurrency and FormatPercent; what: 0, 1, 2.
    static Value format(Args& a, int what) {
        if (a[0].isNull()) errMismatch();
        auto tri = [&](size_t k) {
            if (!a.has(k)) return -2;
            long long n = a[k].type == Value::Type::Bool ? (a[k].b ? -1 : 0) : a[k].toI64();
            if (n != 0 && n != -1 && n != -2) errBadCall();
            return (int)n;
        };
        long long dg = a.has(1) ? a[1].toI64() : -1;
        if (dg < -1 || dg > 99) errBadCall();
        const bool cur = a[0].type == Value::Type::Currency;
        return Value::str(formatNumber(cur ? 0 : a[0].toDouble(), cur ? &a[0].i64 : nullptr, (int)dg, tri(2), tri(3), tri(4), what));
    }
    // The undocumented pair Escape / Unescape, as in JScript.
    static std::string escape(const std::string& s) {
        std::string o; char b[8];
        for (char16_t c : toUtf16(s)) {
            if (c < 128 && (std::isalnum((unsigned char)c) || std::strchr("@*_+-./", (char)c)) && c) o += (char)c;
            else { std::snprintf(b, sizeof b, c < 256 ? "%%%02X" : "%%u%04X", (unsigned)c); o += b; }
        }
        return o;
    }
    static std::string unescape(const std::string& s) {
        std::u16string in = toUtf16(s), o;
        auto hex = [&](size_t at, size_t n, unsigned& v) {
            if (at + n > in.size()) return false;
            v = 0;
            for (size_t k = 0; k < n; ++k) {
                char16_t c = in[at + k]; int d = c >= '0' && c <= '9' ? c - '0' : (c | 0x20) >= 'a' && (c | 0x20) <= 'f' ? (c | 0x20) - 'a' + 10 : -1;
                if (d < 0) return false;
                v = v * 16 + (unsigned)d;
            }
            return true;
        };
        for (size_t i = 0; i < in.size(); ++i) {
            unsigned v;
            if (in[i] == '%' && i + 1 < in.size() && in[i + 1] == 'u' && hex(i + 2, 4, v)) { o += (char16_t)v; i += 5; }
            else if (in[i] == '%' && hex(i + 1, 2, v)) { o += (char16_t)v; i += 2; }
            else o += in[i];
        }
        return fromUtf16(o);
    }
}

#define FN(nm, lo, hi, ...)  {nm, lo, hi, false, [](Interpreter& in, Args& a) -> Value { (void)in; (void)a; __VA_ARGS__ }}
#define RAW(nm, lo, hi, ...) {nm, lo, hi, true,  [](Interpreter& in, Args& a) -> Value { (void)in; (void)a; __VA_ARGS__ }}
#define NULL_IN(k) if (a[k].isNull()) return Value::null()

static const Builtin kBuiltins[] = {
    {"Erase", 1, -1, true, [](Interpreter&, Args& a) -> Value {
        for (size_t k = 0; k < a.size(); ++k) if (!a.refAt(k) || !a.refAt(k)->isArray()) errMismatch();
        for (size_t k = 0; k < a.size(); ++k) {
            Value& v = *a.refAt(k);
            if (v.arr()->pins > 0) raiseErr(10, "This array is fixed or temporarily locked");
            Value old = std::move(v);
            auto ad = std::make_shared<ArrayData>();
            if (old.fixed) ad->allocate(old.arr()->uppers);          // a fixed array keeps its size, emptied
            v = Value::array(ad); v.fixed = old.fixed;
        }
        return Value::empty();
    }, true},
    // ---- strings ----
    FN("Len", 1, 1,      NULL_IN(0); fn::Str t(a[0]); return Value::integer((int32_t)t.len());),
    FN("Left", 2, 2,     size_t n = fn::count(a[1]); NULL_IN(0); return fn::left(a[0], (long long)n);),
    FN("Right", 2, 2,    size_t n = fn::count(a[1]); NULL_IN(0); return fn::right(a[0], (long long)n);),
    FN("Mid", 2, 3,
        if (a[1].isNull() || (a.has(2) && a[2].isNull())) errNull();
        long long st = a[1].toI64(); long long n = a.has(2) ? (long long)fn::count(a[2]) : 0;
        if (st < 1) errBadCall();
        NULL_IN(0); return fn::mid(a[0], st, a.has(2), n);),
    FN("InStr", 2, 4,
        size_t k = a.size() > 2 ? 1 : 0; long long st = 1;
        if (k) { if (a.has(0)) st = a[0].toI64(); if (st < 1) errBadCall(); }
        int mode = fn::compareMode(a, 3);
        NULL_IN(k); NULL_IN(k + 1);
        return Value::integer(fn::instr((size_t)st, a[k], a[k + 1], mode));),
    FN("InStrRev", 2, 4,
        long long st = a.has(2) ? a[2].toI64() : -1;
        if (st == 0 || st < -1) errBadCall();
        int mode = fn::compareMode(a, 3);
        if (a[0].isNull() || a[1].isNull()) errNull();
        fn::Str x(a[0]); fn::Str y(a[1]);
        size_t L = x.len(); size_t m = y.len();
        if (st < 0) st = (long long)L;
        if (L == 0 || (size_t)st > L) return Value::integer(0);
        if (m == 0) return Value::integer((int32_t)st);
        if (m > (size_t)st) return Value::integer(0);
        size_t from = x.bx->byteOf((size_t)st - m);                  // the match must end at or before st
        size_t p = mode ? fn::Folded(x.s()).rfind(fn::Folded(y.s()).s, from) : x.s().rfind(y.s(), from);
        return Value::integer(p == std::string::npos ? 0 : (int32_t)x.bx->unitOf(p) + 1);),
    FN("Replace", 3, 6,  return fn::replace(a);),
    FN("Split", 1, 4,    return fn::split(a);),
    RAW("Join", 1, 2,
        Value v = a[0].isObject() ? in.valueOf(a[0]) : a[0];
        if (v.isNull()) errNull();
        const ArrayData& ad = fn::array(v);
        if (ad.uppers.size() != 1) errMismatch();
        std::string d = a.has(1) ? in.textOf(a[1]) : std::string(" "); std::string out;
        for (size_t k = 0; k < ad.data.size(); ++k) {
            if (ad.data[k].isNull()) errMismatch();
            if (k) out += d;
            appendText(out, in.textOf(ad.data[k]));
        }
        return Value::str(std::move(out));),
    FN("Filter", 2, 4,
        if (a[0].isNull()) errNull();
        std::string h; const std::string& m = fn::text(a[1], h); bool inc = a.has(2) ? a[2].toBool() : true; int mode = fn::compareMode(a, 3);
        const std::string f = mode ? fn::Folded(m).s : m; std::vector<Value> out;
        for (const Value& e : fn::array(a[0]).data) {
            std::string t = in.textOf(e);
            if (((mode ? fn::Folded(t).s : t).find(f) != std::string::npos) == inc) out.push_back(Value::str(t));
        }
        return makeArray(std::move(out));),
    FN("UCase", 1, 1,    NULL_IN(0); std::string h; return Value::str(foldCase(fn::text(a[0], h), true));),
    FN("LCase", 1, 1,    NULL_IN(0); std::string h; return Value::str(foldCase(fn::text(a[0], h), false));),
    FN("Trim", 1, 1,     NULL_IN(0); return Value::str(fn::trim(a[0].toStr(), true, true));),
    FN("LTrim", 1, 1,    NULL_IN(0); return Value::str(fn::trim(a[0].toStr(), true, false));),
    FN("RTrim", 1, 1,    NULL_IN(0); return Value::str(fn::trim(a[0].toStr(), false, true));),
    FN("Space", 1, 1,    return Value::str(std::string(fn::count(a[0]), ' '));),
    FN("String", 2, 2,
        size_t n = fn::count(a[0]); NULL_IN(1); std::string c;
        if (a[1].isString()) { if (a[1].s().empty()) errBadCall(); size_t i = 0; utf8Next(a[1].s(), i); c = a[1].s().substr(0, i); }
        else c = osChr(((a[1].toI64() % 256) + 256) % 256);
        if (c.size() == 1) return Value::str(std::string(n, c[0]));
        std::string out; out.reserve(n * c.size()); for (size_t k = 0; k < n; ++k) out += c;
        return Value::str(std::move(out));),
    FN("StrReverse", 1, 1,
        std::string h; const std::string& s = fn::text(a[0], h); std::string o; o.reserve(s.size());
        for (size_t i = s.size(); i > 0; ) { size_t j = i - 1; while (j > 0 && ((unsigned char)s[j] & 0xC0) == 0x80) --j; o.append(s, j, i - j); i = j; }
        return Value::str(std::move(o));),
    FN("StrComp", 2, 3,
        int mode = fn::compareMode(a, 2); NULL_IN(0); NULL_IN(1); std::string h1; std::string h2;
        const std::string& x = fn::text(a[0], h1); const std::string& y = fn::text(a[1], h2);
        return Value::int16((int16_t)(mode ? textCompare(x, y) : ops::sign(x, y)));),
    FN("Asc", 1, 1,
        std::string h; const std::string& s = fn::text(a[0], h); if (s.empty()) errBadCall();
        size_t i = 0; return Value::int16((int16_t)osAsc(utf8Next(s, i)));),
    FN("AscW", 1, 1,
        std::string h; const std::string& s = fn::text(a[0], h); if (s.empty()) errBadCall();
        size_t i = 0; unsigned long c = utf8Next(s, i);
        if (c > 0xFFFF) c = 0xD800 + ((c - 0x10000) >> 10);
        return Value::int16((int16_t)(uint16_t)c);),
    FN("Chr", 1, 1,      return Value::str(osChr(a[0].toI64()));),
    FN("ChrW", 1, 1,     long long n = a[0].toI64(); if (n < -32768 || n > 65535) errBadCall(); return Value::str(utf8Encode((unsigned long)(uint16_t)n));),
    FN("Escape", 1, 1,   if (a[0].isNull()) errNull(); return Value::str(fn::escape(a[0].toStr()));),
    FN("Unescape", 1, 1, if (a[0].isNull()) errNull(); return Value::str(fn::unescape(a[0].toStr()));),
    // The byte-oriented family reports on the UTF-16 form VBScript keeps, where
    // every unit is two bytes. Half a character cannot be held in an Amber
    // string, so odd byte counts are refused and ChrB is not available.
    FN("LenB", 1, 1,     NULL_IN(0); if (fn::isBytes(a[0])) return Value::count(fn::byteCount(a[0])); fn::Str t(a[0]); return Value::integer((int32_t)(2 * t.len()));),
    FN("AscB", 1, 1,
        if (fn::isBytes(a[0])) { std::string b = a[0].arrRaw()->byteString(); if (b.empty()) errBadCall(); return Value::byteVal((unsigned char)b[0]); }
        std::string h; const std::string& s = fn::text(a[0], h); if (s.empty()) errBadCall();
        size_t i = 0; return Value::byteVal((unsigned char)(utf8Next(s, i) & 0xFF));),
    FN("LeftB", 2, 2,    size_t n = fn::count(a[1]); NULL_IN(0); if (fn::isBytes(a[0])) return fn::midBytes(a[0], 1, true, n); if (n % 2) raiseErr(5, "LeftB: an odd byte count would split a character"); return fn::left(a[0], (long long)n / 2);),
    FN("RightB", 2, 2,   size_t n = fn::count(a[1]); NULL_IN(0);
        if (fn::isBytes(a[0])) { size_t len = fn::byteCount(a[0]), k = std::min(n, len); return fn::midBytes(a[0], len - k + 1, true, k); }
        if (n % 2) raiseErr(5, "RightB: an odd byte count would split a character"); return fn::right(a[0], (long long)n / 2);),
    FN("MidB", 2, 3,
        if (a[1].isNull() || (a.has(2) && a[2].isNull())) errNull();
        long long st = a[1].toI64(); long long n = a.has(2) ? (long long)fn::count(a[2]) : 0;
        if (st < 1) errBadCall();
        if (fn::isBytes(a[0])) return fn::midBytes(a[0], (size_t)st, a.has(2), (size_t)n);
        if (st % 2 == 0) raiseErr(5, "MidB: start must be an odd byte position");
        if (n % 2) raiseErr(5, "MidB: an odd byte count would split a character");
        NULL_IN(0); return fn::mid(a[0], (st + 1) / 2, a.has(2), n / 2);),
    FN("InStrB", 2, 4,
        size_t k = a.size() > 2 ? 1 : 0; long long st = 1;
        if (k) { if (a.has(0)) st = a[0].toI64(); if (st < 1) errBadCall(); }
        NULL_IN(k); NULL_IN(k + 1);
        if (fn::isBytes(a[k])) return Value::integer(fn::findBytes(a[k], a[k + 1], (size_t)st));
        int32_t p = fn::instr((size_t)(st + 1) / 2, a[k], a[k + 1], 0);
        return Value::integer(p ? 2 * p - 1 : 0);),
    FN("ChrB", 1, 1,     raiseErr(445, "ChrB is not supported: a single byte is not a character here. Use Chr or ChrW");),

    // ---- conversion ----
    FN("CInt", 1, 1,     long long n; if (!fn::radix16(a[0], n)) n = fn::toRange(a[0], -32768, 32767); return Value::int16((int16_t)n);),
    FN("CLng", 1, 1,     return Value::integer((int32_t)fn::toRange(a[0], INT32_MIN, INT32_MAX));),
    FN("CLngLng", 1, 1,  return fn::toLongLong(a[0]);),
    FN("CByte", 1, 1,    if (a[0].type == Value::Type::Bool) return Value::byteVal(a[0].b ? 255 : 0); return Value::byteVal((unsigned char)fn::toRange(a[0], 0, 255));),
    FN("CDbl", 1, 1,     return Value::number(a[0].toDouble());),
    FN("CSng", 1, 1,     double d = a[0].toDouble(); if (std::fabs(d) > 3.4028235677973366e38) errOverflow(); return Value::sng(d);),
    FN("CCur", 1, 1,     return fn::toCurrency(a[0]);),
    FN("CStr", 1, 1,     return a[0].isString() ? a[0] : Value::str(a[0].toStr());),
    FN("CBool", 1, 1,    return Value::boolean(a[0].toBool());),
    FN("CDate", 1, 1,    if (a[0].isNull()) errNull(); return a[0].isDate() ? a[0] : Value::date(toDateSerial(a[0]));),
    FN("Int", 1, 1,      return fn::whole(a[0], false);),
    FN("Fix", 1, 1,      return fn::whole(a[0], true);),
    FN("Round", 1, 2,    if (a[0].isNull()) errNull(); if (a[0].type == Value::Type::Bool) return a[0]; return fn::round(a[0], a.has(1) ? a[1].toI64() : 0);),
    FN("Hex", 1, 1,      NULL_IN(0); char b[24]; std::snprintf(b, sizeof b, "%llX", fn::bits(a[0])); return Value::str(b);),
    FN("Oct", 1, 1,      NULL_IN(0); char b[32]; std::snprintf(b, sizeof b, "%llo", fn::bits(a[0])); return Value::str(b);),

    // ---- mathematics ----
    FN("Abs", 1, 1,      return fn::abs(a[0]);),
    FN("Sgn", 1, 1,      double d = a[0].toDouble(); return Value::int16(d > 0 ? 1 : d < 0 ? -1 : 0);),
    FN("Sqr", 1, 1,      double d = a[0].toDouble(); if (d < 0) errBadCall(); return Value::number(std::sqrt(d));),
    FN("Sin", 1, 1,      return Value::number(osMath(MathFn::Sin, a[0].toDouble()));),
    FN("Cos", 1, 1,      return Value::number(osMath(MathFn::Cos, a[0].toDouble()));),
    FN("Tan", 1, 1,      double d = a[0].toDouble(); return Value::number(osMath(MathFn::Sin, d) / osMath(MathFn::Cos, d));),
    FN("Atn", 1, 1,      return Value::number(osMath(MathFn::Atn, a[0].toDouble()));),
    FN("Exp", 1, 1,      return ops::dbl(osMath(MathFn::Exp, a[0].toDouble()));),
    FN("Log", 1, 1,      double d = a[0].toDouble(); if (!(d > 0)) errBadCall(); return Value::number(osMath(MathFn::Log, d));),
    FN("Rnd", 0, 1,      return fn::rnd(a.has(0) ? a[0].toDouble() : 1.0);),
    FN("Randomize", 0, 1,
        if (a.has(0)) { double d = a[0].toDouble(); uint64_t u; std::memcpy(&u, &d, 8); fn::randomize((uint32_t)(u >> 32)); }
        else { float f = (float)fn::timer(); uint32_t u; std::memcpy(&u, &f, 4); fn::randomize(u); }
        return Value::empty();),
    FN("RGB", 3, 3,
        long v = 0; for (size_t k = 0; k < 3; ++k) { long long c = a[k].toI64(); if (c < 0) errBadCall(); v |= (long)std::min(c, 255LL) << (8 * k); }
        return Value::integer((int32_t)v);),

    // ---- dates and times ----
    FN("Now", 0, 0,      return Value::date(nowSerial());),
    FN("Date", 0, 0,     return Value::date(std::floor(nowSerial()));),
    FN("Time", 0, 0,     double s = nowSerial(); return Value::date(s - std::floor(s));),
    FN("Timer", 0, 0,    return Value::sng(fn::timer());),
    FN("Year", 1, 1,     return fn::datePiece(a, &DateParts::y);),
    FN("Month", 1, 1,    return fn::datePiece(a, &DateParts::mo);),
    FN("Day", 1, 1,      return fn::datePiece(a, &DateParts::d);),
    FN("Hour", 1, 1,     return fn::datePiece(a, &DateParts::h);),
    FN("Minute", 1, 1,   return fn::datePiece(a, &DateParts::mi);),
    FN("Second", 1, 1,   return fn::datePiece(a, &DateParts::se);),
    FN("Weekday", 1, 2,
        int fd = a.has(1) ? normFirstDay(a[1].toI64()) : 1; NULL_IN(0);
        long day; long secs; fn::split(a[0], day, secs); return Value::int16((int16_t)weekdayFrom(day, fd));),
    FN("WeekdayName", 1, 3,
        long long n = a[0].toI64(); int fd = a.has(2) ? normFirstDay(a[2].toI64()) : 1;
        if (n < 1 || n > 7) errBadCall();
        return Value::str(osDayName((int)(n - 1 + fd - 1) % 7, a.has(1) && a[1].toBool()));),
    FN("MonthName", 1, 2,
        if (a.has(1) && a[1].isNull()) errNull(); long long n = a[0].toI64(); if (n < 1 || n > 12) errBadCall(); return Value::str(osMonthName((int)n, a.has(1) && a[1].toBool()));),
    FN("DateSerial", 3, 3, return Value::date(dateSerial(a[0].toI64(), a[1].toI64(), a[2].toI64()));),
    FN("TimeSerial", 3, 3, return Value::date(timeSerial(a[0].toI64(), a[1].toI64(), a[2].toI64()));),
    FN("DateValue", 1, 1,  return Value::date(std::trunc(fn::dateText(a[0])));),
    FN("TimeValue", 1, 1,  long day; long secs; splitSerial(fn::dateText(a[0]), day, secs); return Value::date(timeFrac(secs));),
    FN("DateAdd", 3, 3,    return fn::dateAdd(a);),
    FN("DateDiff", 3, 5,   return fn::dateDiff(a);),
    FN("DatePart", 2, 4,   return fn::datePart(a);),

    // ---- formatting ----
    FN("FormatDateTime", 1, 2,
        long long f = a.has(1) ? a[1].toI64() : 0; if (f < 0 || f > 4) errBadCall(); if (a[0].isNull()) errMismatch();
        return Value::str(osFormatDateTime(toDateSerial(a[0]), (int)f));),
    FN("FormatNumber", 1, 5,   return fn::format(a, 0);),
    FN("FormatCurrency", 1, 5, return fn::format(a, 1);),
    FN("FormatPercent", 1, 5,  return fn::format(a, 2);),

    // ---- arrays and types ----
    RAW("Array", 0, -1,  std::vector<Value> v(a.begin(), a.end()); for (auto& x : v) x.fixed = false; return makeArray(std::move(v));),
    FN("UBound", 1, 2,
        if (!a[0].isArray()) errMismatch();
        const ArrayData& ad = *a[0].arrRaw(); long long d = a.has(1) ? a[1].toI64() : 1;
        if (d < 1 || d > (long long)ad.uppers.size()) raiseErr(9, "Subscript out of range");
        return Value::integer(ad.uppers[(size_t)d - 1]);),
    FN("LBound", 1, 2,
        if (!a[0].isArray()) errMismatch();
        const ArrayData& ad = *a[0].arrRaw(); long long d = a.has(1) ? a[1].toI64() : 1;
        if (d < 1 || d > (long long)ad.uppers.size()) raiseErr(9, "Subscript out of range");
        return Value::integer(ad.lower((size_t)d - 1));),
    RAW("IsArray", 1, 1,   return Value::boolean(a[0].isArray());),
    RAW("IsObject", 1, 1,  return Value::boolean(a[0].isObject());),
    RAW("IsEmpty", 1, 1,   Value v = a[0].isObject() && a[0].ref ? fn::ask(in, a[0]) : a[0]; return Value::boolean(v.isEmpty());),
    RAW("IsNull", 1, 1,    Value v = a[0].isObject() && a[0].ref ? fn::ask(in, a[0]) : a[0]; return Value::boolean(v.isNull());),
    RAW("IsNumeric", 1, 1, return Value::boolean(fn::ask(in, a[0]).looksNumeric());),
    RAW("IsDate", 1, 1,
        const Value v = fn::ask(in, a[0]); double d; return Value::boolean(v.isDate() || (v.isString() && osParseDate(v.s(), false, d) == 0));),
    RAW("TypeName", 1, 1,  return Value::str(a[0].typeNameStr());),
    RAW("VarType", 1, 1,
        return Value::int16((int16_t)(a[0].isObject() && a[0].ref ? fn::ask(in, a[0]) : a[0]).varType());),

    // ---- dialogs ----
    FN("MsgBox", 1, 5,     return Value::integer((int32_t)ui::msgBox(plainText(in, a[0]), a.has(1) ? (long)a[1].toI64() : 0, a.has(2) ? plainText(in, a[2]) : "", 0));),
    FN("InputBox", 1, 7,
        std::string out; bool pos = a.has(3) && a.has(4) && !a[3].isEmpty() && !a[4].isEmpty();
        if (!ui::inputBox(plainText(in, a[0]), a.has(1) ? plainText(in, a[1]) : "", a.has(2) ? plainText(in, a[2]) : "", out,
                          pos, pos ? a[3].toLong() : 0, pos ? a[4].toLong() : 0)) return Value::empty();
        return Value::str(out);),

    // ---- objects, code, engine ----
    FN("CreateObject", 1, 2, return createComObject(a[0].toStr(), a.has(1) ? a[1].toStr() : "");),
    FN("GetObject", 0, 2,    return getComObject(a.has(0) ? a[0].toStr() : "", a.has(0), a.has(1) ? a[1].toStr() : "");),
    FN("LoadPicture", 1, 1,  return loadPicture(a[0].toStr());),
    FN("GetRef", 1, 1,       if (!a[0].isString()) errMismatch(); return in.makeFuncRef(a[0].s());),
    RAW("Eval", 1, 1,        if (a[0].isObject()) a[0] = in.valueOf(a[0]); return a[0].isString() ? in.evalString(a[0].s()) : a[0];),
    FN("Execute", 1, 1,      if (!a[0].isString()) errMismatch(); in.executeString(a[0].s(), false); return Value::empty();),
    FN("ExecuteGlobal", 1, 1, if (!a[0].isString()) errMismatch(); in.executeString(a[0].s(), true); return Value::empty();),
    FN("ScriptEngine", 0, 0, return Value::str("Amber");),
    FN("ScriptEngineMajorVersion", 0, 0, return Value::integer(AMBER_VERSION_MAJOR);),
    FN("ScriptEngineMinorVersion", 0, 0, return Value::integer(AMBER_VERSION_MINOR);),
    FN("ScriptEngineBuildVersion", 0, 0, return Value::integer(AMBER_VERSION_BUILD);),
    FN("GetLocale", 0, 0,    return Value::integer(g_loc.lcid);),
    FN("SetLocale", 0, 1,
        int prev = g_loc.lcid; int id = 0;
        if (a.has(0) && a[0].isString() && !a[0].looksNumeric()) { if (!a[0].s().empty() && !localeByName(a[0].s(), id)) raiseErr(447, standardError(447)); }
        else if (a.has(0)) id = a[0].toLong();
        localeApply(id);
        return Value::integer(prev);),
};
#undef FN
#undef RAW
#undef NULL_IN

void Interpreter::registerBuiltins() {
    for (const Builtin& b : kBuiltins) symbol(b.name)->bi = &b;
}
Value Interpreter::createNative(const std::string& n) {
    if (n == "dictionary")  return Value::object(std::make_shared<DictionaryObject>());
    if (n == "list")        return Value::object(std::make_shared<ListObject>());
    if (n == "regexp")      return Value::object(std::make_shared<RegExpObject>());
    if (n == "filesystem")  return Value::object(std::make_shared<FileSystemObject>());
    if (n == "shell")       return Value::object(std::make_shared<ShellObject>());
    if (n == "sound")       return Value::object(std::make_shared<SoundObject>());
    if (n == "console")     return Value::object(std::make_shared<ConsoleObject>());
    if (n == "textwindow")  return Value::object(std::make_shared<TextWindowObject>());
    if (n == "mouse")       return Value::object(makeMouseObj());
    if (n == "screen")      return Value::object(makeScreenObj());
    if (n == "keyboard")    return Value::object(makeKeyboardObj());
    if (n == "clipboard")   return Value::object(makeClipboardObj());
    return Value::missing();
}
Interpreter::Interpreter() {
    frames.emplace_back(new Frame());
    cur = frames[0].get();
    errObj = std::make_shared<ErrObject>();
    host = std::make_shared<AmberObject>();
    setupConstants();
    registerBuiltins();
    // Err and Amber behave like built-in constants: always there, not declared.
    Sym* e = symbol("Err");   e->hasConst = true; e->bconst = Value::object(errObj);
    Sym* h = symbol("Amber"); h->hasConst = true; h->bconst = Value::object(host);
}

// ======================================================= WINDOWS PLATFORM LAYER
#ifdef _WIN32
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <oleauto.h>
#include <ocidl.h>
#include <olectl.h>
#include <mmsystem.h>    // PlaySound
#include <shlobj.h>      // special folders, shell links
#include <shellapi.h>
#include <io.h>
#include <share.h>       // _SH_DENYWR

static std::wstring utf8ToWide(const std::string& s) { std::u16string u = toUtf16(s); return std::wstring(u.begin(), u.end()); }
static std::string wideToUtf8(const wchar_t* w, size_t len) {
    if (!w || !len) return std::string();
    return fromUtf16(std::u16string(w, w + len));
}
static std::string wideToUtf8(const wchar_t* w) { return wideToUtf8(w, w ? wcslen(w) : 0); }
static std::string bstrToUtf8(BSTR b) { return wideToUtf8(b, b ? SysStringLen(b) : 0); }
static std::string fullPathName(const std::string& p) {
    std::wstring w = utf8ToWide(p);
    wchar_t brief[600];
    DWORD n = GetFullPathNameW(w.c_str(), 600, brief, nullptr);
    if (n < 600) return wideToUtf8(brief, n);
    std::wstring full(n, L'\0');
    n = GetFullPathNameW(w.c_str(), n, &full[0], nullptr);
    return n < full.size() ? wideToUtf8(full.data(), n) : std::string();
}

static std::string fromCodePage(UINT cp, const std::string& s) {
    if (s.empty()) return s;
    int n = MultiByteToWideChar(cp, 0, s.data(), (int)s.size(), nullptr, 0);
    if (n <= 0) return cp1252ToUtf8(s);
    std::wstring w((size_t)n, L'\0');
    MultiByteToWideChar(cp, 0, s.data(), (int)s.size(), &w[0], n);
    return wideToUtf8(w.data(), w.size());
}
static std::string toCodePage(UINT cp, const std::string& s) {
    std::wstring w = utf8ToWide(s);
    if (w.empty()) return std::string();
    int n = WideCharToMultiByte(cp, 0, w.data(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string o((size_t)std::max(n, 0), '\0');
    if (n > 0) WideCharToMultiByte(cp, 0, w.data(), (int)w.size(), &o[0], n, nullptr, nullptr);
    return o;
}
// A machine set to use UTF-8 everywhere has no ANSI code page to fall back on;
// text that is not UTF-8 is then most likely Windows-1252.
static std::string ansiToUtf8(const std::string& s) { return GetACP() == CP_UTF8 ? cp1252ToUtf8(s) : fromCodePage(CP_ACP, s); }
static std::string utf8ToAnsi(const std::string& s) { return GetACP() == CP_UTF8 ? utf8ToCp1252(s) : toCodePage(CP_ACP, s); }
static std::string osError(long code) {
    wchar_t* p = nullptr;
    DWORD n = FormatMessageW(FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS,
                             nullptr, (DWORD)code, 0, (LPWSTR)&p, 0, nullptr);
    while (n && (p[n - 1] == L'\r' || p[n - 1] == L'\n' || p[n - 1] == L' ' || p[n - 1] == L'.')) --n;
    std::string s = n ? wideToUtf8(p, n) : std::string();
    if (p) LocalFree(p);
    return s;
}

// ------------------------------------------------------------ locale
// When the locale came from the machine, ask for LOCALE_USER_DEFAULT rather than
// the numeric id: only that one includes the user's own customisations.
static LCID localeLcid() { return g_loc.fromOS ? (LCID)LOCALE_USER_DEFAULT : (LCID)g_loc.lcid; }
static std::string localeText(LCID lcid, LCTYPE what, const char* fallback) {
    wchar_t buf[128];
    int n = GetLocaleInfoW(lcid, what, buf, 128);
    return n < 1 ? std::string(fallback) : wideToUtf8(buf, (size_t)n - 1);
}
static int localeInt(LCID lcid, LCTYPE what, int fallback) { std::string s = localeText(lcid, what, ""); return s.empty() ? fallback : std::atoi(s.c_str()); }
static void localeApply(int lcid) {
    if (lcid && !IsValidLocale((LCID)lcid, LCID_INSTALLED)) raiseErr(447, standardError(447));
    LCID use = lcid ? (LCID)lcid : (LCID)LOCALE_USER_DEFAULT;
    g_loc.fromOS            = lcid == 0;
    g_loc.lcid              = lcid ? lcid : (int)GetUserDefaultLCID();
    g_loc.decimalSep        = localeText(use, LOCALE_SDECIMAL, ".");
    g_loc.thousandsSep      = localeText(use, LOCALE_STHOUSAND, ",");
    g_loc.currencySym       = localeText(use, LOCALE_SCURRENCY, "$");
    g_loc.currencyDecimal   = localeText(use, LOCALE_SMONDECIMALSEP, ".");
    g_loc.currencyThousands = localeText(use, LOCALE_SMONTHOUSANDSEP, ",");
    g_loc.currencyPos       = localeInt(use, LOCALE_ICURRENCY, 0);
    g_loc.currencyNeg       = localeInt(use, LOCALE_INEGCURR, 0);
    g_loc.digits            = localeInt(use, LOCALE_IDIGITS, 2);
    g_loc.currencyDigits    = localeInt(use, LOCALE_ICURRDIGITS, 2);
    g_loc.leadingZero       = localeInt(use, LOCALE_ILZERO, 1) != 0;
    g_loc.negParens         = localeInt(use, LOCALE_INEGNUMBER, 1) == 0;
    g_loc.dayFirst          = localeInt(use, LOCALE_IDATE, 0) == 1;
    g_loc.firstDay          = (localeInt(use, LOCALE_IFIRSTDAYOFWEEK, 6) + 1) % 7 + 1;      // the OS counts from Monday
    int fw                  = localeInt(use, LOCALE_IFIRSTWEEKOFYEAR, 0);
    g_loc.firstWeek         = fw == 2 ? 2 : fw == 1 ? 3 : 1;
    g_loc.codePage          = (unsigned)localeInt(use, LOCALE_IDEFAULTANSICODEPAGE, 0);      // 0, CP_ACP: this language has none
}
// The character behind a number from 0 to 255, or two bytes in one number where the
// machine itself uses such characters (Japanese, Chinese, Korean).
static std::string osChr(long long n) {
    const UINT cp = g_loc.codePage; const char b[2] = {(char)(n >> 8), (char)n}; const int two = n > 255 || n < 0;
    if (two && (n < -32768 || n > 65535 || !IsDBCSLeadByte((BYTE)b[0]))) errBadCall();
    wchar_t w[4]; int k = MultiByteToWideChar(cp, 0, two ? b : b + 1, 1 + two, w, 4);
    return k > 0 ? wideToUtf8(w, (size_t)k) : utf8Encode((unsigned long)(n & 0xFF));
}
static int osAsc(unsigned long c) {                                  // 63, a question mark, when the code page does not have it
    wchar_t w = c > 0xFFFF ? L'?' : (wchar_t)c; char b[4] = {0};
    int n = WideCharToMultiByte(g_loc.codePage, 0, &w, 1, b, 4, nullptr, nullptr);
    return n == 2 ? (int16_t)(uint16_t)((unsigned char)b[0] << 8 | (unsigned char)b[1]) : n == 1 ? (unsigned char)b[0] : 63;
}
static bool localeByName(const std::string& name, int& lcid) { lcid = (int)LocaleNameToLCID(utf8ToWide(name).c_str(), 0); return lcid != 0; }
static int hrNumber(HRESULT hr) { return hr == DISP_E_OVERFLOW ? 6 : 13; }
static int osParseNumber(const std::string& s, double& out) {
    HRESULT hr = VarR8FromStr((LPOLESTR)utf8ToWide(s).c_str(), localeLcid(), 0, &out);
    return SUCCEEDED(hr) ? 0 : hrNumber(hr);
}
static bool osParseCurrency(const std::string& s, long long& out) {
    CY c; c.int64 = 0;
    if (FAILED(VarCyFromStr((LPOLESTR)utf8ToWide(s).c_str(), localeLcid(), 0, &c))) return false;
    out = c.int64;
    return true;
}
// VBScript calculates with the C library that is part of Windows. Asking the same
// one gives the same result, to the last bit.
static double osMath(MathFn f, double x, double y) {
    typedef double (__cdecl *Fn1)(double); typedef double (__cdecl *Fn2)(double, double);
    static const HMODULE lib = LoadLibraryW(L"msvcrt.dll");
    static void* found[6] = {};
    static const char* const names[6] = {"sin", "cos", "atan", "exp", "log", "pow"};
    void*& p = found[(int)f];
    if (!p && lib) p = (void*)GetProcAddress(lib, names[(int)f]);
    if (p) return f == MathFn::Pow ? ((Fn2)p)(x, y) : ((Fn1)p)(x);
    switch (f) {
        case MathFn::Sin: return std::sin(x);   case MathFn::Cos: return std::cos(x);
        case MathFn::Atn: return std::atan(x);  case MathFn::Exp: return std::exp(x);
        case MathFn::Log: return std::log(x);   default:          return std::pow(x, y);
    }
}
static int osParseDate(const std::string& s, bool us, double& out) {
    HRESULT hr = VarDateFromStr((LPOLESTR)utf8ToWide(s).c_str(), us ? 0x409 : localeLcid(), 0, &out);
    return SUCCEEDED(hr) ? 0 : hrNumber(hr);
}
static int osTwoDigitYearMax() {
    static int year = 0;
    if (!year) { DWORD v = 0; year = GetCalendarInfoW(LOCALE_USER_DEFAULT, CAL_GREGORIAN, CAL_ITWODIGITYEARMAX | CAL_RETURN_NUMBER, nullptr, 0, &v) && v >= 99 && v <= 9999 ? (int)v : 2029; }
    return year;
}
static std::string osDateToStr(double serial) {
    BSTR b = nullptr;
    if (FAILED(VarBstrFromDate(serial, localeLcid(), 0, &b))) errOverflow();
    std::string s = bstrToUtf8(b);
    SysFreeString(b);
    return s;
}
static SYSTEMTIME systemTime(const DateParts& p) {
    SYSTEMTIME st; ZeroMemory(&st, sizeof st);
    st.wYear = (WORD)p.y; st.wMonth = (WORD)p.mo; st.wDay = (WORD)p.d;
    st.wHour = (WORD)p.h; st.wMinute = (WORD)p.mi; st.wSecond = (WORD)p.se;
    return st;
}
static std::string osFormatDateTime(double serial, int fmt) {
    if (fmt == 0) return osDateToStr(serial);
    SYSTEMTIME st = systemTime(dateParts(serial));
    wchar_t buf[256]; LCID lc = localeLcid(); int n = 0;
    if (fmt == 1) n = GetDateFormatW(lc, DATE_LONGDATE, &st, nullptr, buf, 256);
    if (fmt == 2) n = GetDateFormatW(lc, DATE_SHORTDATE, &st, nullptr, buf, 256);
    if (fmt == 3) n = GetTimeFormatW(lc, 0, &st, nullptr, buf, 256);
    if (fmt == 4) {                                                  // hh:mm on a 24-hour clock, whatever the locale prefers
        char b[16]; std::snprintf(b, sizeof b, "%02d", (int)st.wHour); std::string t = b + localeText(lc, LOCALE_STIME, ":");
        std::snprintf(b, sizeof b, "%02d", (int)st.wMinute); return t + b;
    }
    if (n < 1) return osDateToStr(serial);                           // years before 1601
    return wideToUtf8(buf, (size_t)n - 1);
}
static std::string osMonthName(int mo, bool abbrev) {
    return localeText(localeLcid(), (abbrev ? LOCALE_SABBREVMONTHNAME1 : LOCALE_SMONTHNAME1) + (LCTYPE)(mo - 1), "");
}
static std::string osDayName(int idx, bool abbrev) {                 // the OS numbers days from Monday
    return localeText(localeLcid(), (abbrev ? LOCALE_SABBREVDAYNAME1 : LOCALE_SDAYNAME1) + (LCTYPE)((idx + 6) % 7), "");
}
static int textCompare(const std::string& a, const std::string& b) {
    std::wstring x = utf8ToWide(a), y = utf8ToWide(b);
    int r = CompareStringW(localeLcid(), NORM_IGNORECASE, x.data(), (int)x.size(), y.data(), (int)y.size());
    return r ? r - CSTR_EQUAL : ops::sign(foldCase(a, false), foldCase(b, false));
}
static LocalNow localNow() {
    SYSTEMTIME t; GetLocalTime(&t);
    return {t.wYear, t.wMonth, t.wDay, t.wHour, t.wMinute, t.wSecond, t.wMilliseconds / 1000.0};
}

// ------------------------------------------------------------ standard streams
// Text goes to a console as UTF-16, so every character shows whatever the code
// page; to a file or pipe it goes as UTF-8, byte for byte.
static bool isConsole(HANDLE h) { DWORD m; return h && h != INVALID_HANDLE_VALUE && GetConsoleMode(h, &m) != 0; }
static void rawWrite(HANDLE h, const std::string& s) {
    if (!h || h == INVALID_HANDLE_VALUE || s.empty()) return;
    if (isConsole(h)) {
        std::wstring w = utf8ToWide(s);
        for (size_t i = 0; i < w.size(); ) { DWORD n = 0; if (!WriteConsoleW(h, w.data() + i, (DWORD)std::min(w.size() - i, (size_t)8000), &n, nullptr) || !n) return; i += n; }
        return;
    }
    for (size_t i = 0; i < s.size(); ) { DWORD n = 0; if (!WriteFile(h, s.data() + i, (DWORD)std::min(s.size() - i, (size_t)65536), &n, nullptr) || !n) return; i += n; }
}
static void outWrite(int which, const std::string& text) { rawWrite(GetStdHandle(which == 2 ? STD_ERROR_HANDLE : STD_OUTPUT_HANDLE), text); }
static bool stdinRead(std::string& text) {
    HANDLE h = GetStdHandle(STD_INPUT_HANDLE);
    if (!h || h == INVALID_HANDLE_VALUE) return false;
    DWORD n = 0;
    if (isConsole(h)) {
        wchar_t b[2048];
        if (!ReadConsoleW(h, b, 2048, &n, nullptr) || n == 0 || b[0] == 26) return false;       // Ctrl+Z ends the input
        text += wideToUtf8(b, n);
        return true;
    }
    static std::string part;                                         // an incomplete last line
    char b[8192];
    if (!ReadFile(h, b, sizeof b, &n, nullptr) || n == 0) { text += childText(part); part.clear(); return false; }
    part.append(b, n);
    size_t cut = part.rfind('\n');
    cut = cut == std::string::npos ? (isPlainAscii(part.data(), part.size()) ? part.size() : 0) : cut + 1;
    text += childText(part.substr(0, cut));
    part.erase(0, cut);
    return true;
}
// Wait without starving COM: while this thread sleeps, messages are still handled.
static void pumpWait(HANDLE h, DWORD ms) {
    DWORD start = GetTickCount();
    while (true) {
        DWORD spent = GetTickCount() - start, left = ms == INFINITE ? INFINITE : spent >= ms ? 0 : ms - spent;
        DWORD r = MsgWaitForMultipleObjects(h ? 1 : 0, &h, FALSE, left, QS_ALLINPUT);
        if (r == WAIT_TIMEOUT || r == WAIT_FAILED || (h && r == WAIT_OBJECT_0)) return;
        MSG m;
        while (PeekMessageW(&m, nullptr, 0, 0, PM_REMOVE)) { TranslateMessage(&m); DispatchMessageW(&m); }
        if (ms != INFINITE && GetTickCount() - start >= ms) return;
    }
}
static void sleepMs(long long ms) { if (ms > 0) pumpWait(nullptr, (DWORD)std::min(ms, 0x7FFFFFFFLL)); }
static std::string hostExePath() {
    std::vector<wchar_t> b(32768);
    DWORD n = GetModuleFileNameW(nullptr, b.data(), (DWORD)b.size());
    return wideToUtf8(b.data(), n);
}

// ------------------------------------------------------------ processes
static std::string childText(const std::string& b)  { return isValidUtf8(b) ? b : fromCodePage(CP_OEMCP, b); }
static std::string childBytes(const std::string& t) { return isPlainAscii(t.data(), t.size()) ? t : toCodePage(CP_OEMCP, t); }
// An OS error under its own number, as WSH reports it: -2147024894 is "file not found".
[[noreturn]] static void raiseWin(DWORD err, const std::string& what) {
    throw AmberError((long)HRESULT_FROM_WIN32(err), osError((long)err) + ": '" + what + "'");
}
[[noreturn]] static void raiseReg(LONG err, const char* what, const std::string& key) {
    throw AmberError((long)HRESULT_FROM_WIN32((DWORD)err), std::string(what) + " \"" + key + "\"" + (std::strstr(what, "open") ? " for reading." : "."), "WshShell");
}
struct WinChild : ChildProcess {
    // Two threads empty the child's output into these buffers, so it can never
    // block on a full pipe that nobody is reading yet.
    struct Pipe { HANDLE h = nullptr, event = nullptr; CRITICAL_SECTION cs; std::string data; bool ended = false; };
    std::shared_ptr<Pipe> out[3];
    HANDLE process = nullptr, in = nullptr; DWORD pid = 0;
    static DWORD WINAPI pump(LPVOID arg) {
        std::unique_ptr<std::shared_ptr<Pipe>> hold((std::shared_ptr<Pipe>*)arg);
        Pipe& p = **hold; char b[8192];
        while (true) {
            DWORD n = 0; BOOL ok = ReadFile(p.h, b, sizeof b, &n, nullptr);
            EnterCriticalSection(&p.cs);
            if (ok && n) p.data.append(b, n); else p.ended = true;
            SetEvent(p.event);
            bool stop = p.ended;
            LeaveCriticalSection(&p.cs);
            if (stop) return 0;
        }
    }
    static std::shared_ptr<Pipe> makePipe(HANDLE h) {
        std::shared_ptr<Pipe> p(new Pipe(), [](Pipe* q) { if (q->h) CloseHandle(q->h); if (q->event) CloseHandle(q->event); DeleteCriticalSection(&q->cs); delete q; });
        InitializeCriticalSection(&p->cs);
        p->h = h; p->event = CreateEventW(nullptr, TRUE, FALSE, nullptr);
        auto* arg = new std::shared_ptr<Pipe>(p);
        HANDLE t = CreateThread(nullptr, 0, pump, arg, 0, nullptr);
        if (t) CloseHandle(t); else { delete arg; p->ended = true; SetEvent(p->event); }
        return p;
    }
    ~WinChild() override { closeInput(); if (process) CloseHandle(process); }
    bool read(int which, std::string& bytes) override {
        Pipe& p = *out[which];
        while (true) {
            EnterCriticalSection(&p.cs);
            bool got = !p.data.empty(), end = p.ended;
            if (got) bytes.swap(p.data);
            p.data.clear();
            if (!end) ResetEvent(p.event);
            LeaveCriticalSection(&p.cs);
            if (got) return true;
            if (end) return false;
            pumpWait(p.event, INFINITE);
        }
    }
    void write(const std::string& b) override { if (in) for (size_t i = 0; i < b.size(); ) { DWORD n = 0; if (!WriteFile(in, b.data() + i, (DWORD)(b.size() - i), &n, nullptr)) raiseWin(GetLastError(), "StdIn"); if (!n) return; i += n; } }
    void closeInput() override { if (in) { CloseHandle(in); in = nullptr; } }
    bool running() override { return WaitForSingleObject(process, 0) == WAIT_TIMEOUT; }
    int exitCode() override { DWORD c = 0; GetExitCodeProcess(process, &c); return (int)c; }
    long id() override { return (long)pid; }
    void terminate() override { TerminateProcess(process, 0); WaitForSingleObject(process, 2000); }
};
// "echo", "dir" and the like are not programs but commands of cmd.exe. WSH fails
// on them; here they simply work.
static std::string throughCmd(const std::string& cmd) {
    static const std::set<std::string> words = {"assoc","call","copy","date","del","dir","echo","erase","for","ftype","if","md","mkdir","mklink","move",
        "path","rd","ren","rename","rmdir","set","start","time","title","type","ver","verify","vol"};
    size_t a = cmd.find_first_not_of(" \t"), e = cmd.find_first_of(" \t/", a == std::string::npos ? 0 : a);
    if (a == std::string::npos || !words.count(toLower(cmd.substr(a, e == std::string::npos ? e : e - a)))) return cmd;
    return "cmd.exe /d /s /c \"" + cmd + "\"";
}
static std::shared_ptr<ChildProcess> processStart(const std::string& cmd0) {
    std::string cmd = throughCmd(cmd0);
    SECURITY_ATTRIBUTES sa = {sizeof sa, nullptr, TRUE};
    HANDLE r[3] = {}, w[3] = {};
    for (int k = 0; k < 3; ++k) {
        if (!CreatePipe(&r[k], &w[k], &sa, 0)) raiseWin(GetLastError(), cmd);
        SetHandleInformation(k == 0 ? w[k] : r[k], HANDLE_FLAG_INHERIT, 0);
    }
    STARTUPINFOW si; ZeroMemory(&si, sizeof si); si.cb = sizeof si;
    si.dwFlags = STARTF_USESTDHANDLES; si.hStdInput = r[0]; si.hStdOutput = w[1]; si.hStdError = w[2];
    PROCESS_INFORMATION pi; ZeroMemory(&pi, sizeof pi);
    std::wstring line = utf8ToWide(cmd); line.push_back(0);
    BOOL ok = CreateProcessW(nullptr, &line[0], nullptr, nullptr, TRUE, CREATE_NO_WINDOW, nullptr, nullptr, &si, &pi);
    DWORD err = GetLastError();
    CloseHandle(r[0]); CloseHandle(w[1]); CloseHandle(w[2]);
    if (!ok) { CloseHandle(w[0]); CloseHandle(r[1]); CloseHandle(r[2]); raiseWin(err, cmd); }
    CloseHandle(pi.hThread);
    auto c = std::make_shared<WinChild>();
    c->process = pi.hProcess; c->pid = pi.dwProcessId; c->in = w[0];
    c->out[1] = WinChild::makePipe(r[1]); c->out[2] = WinChild::makePipe(r[2]);
    return c;
}
// Shell.Run starts programs, but also opens documents, folders and web
// addresses with whatever is registered for them.
static int processRun(const std::string& cmd, int style, bool hasStyle, bool wait) {
    std::wstring line = utf8ToWide(throughCmd(cmd));
    STARTUPINFOW si; ZeroMemory(&si, sizeof si); si.cb = sizeof si;
    if (hasStyle) { si.dwFlags = STARTF_USESHOWWINDOW; si.wShowWindow = (WORD)style; }
    PROCESS_INFORMATION pi; ZeroMemory(&pi, sizeof pi);
    std::wstring buf = line; buf.push_back(0);
    HANDLE process = nullptr;
    if (CreateProcessW(nullptr, &buf[0], nullptr, nullptr, FALSE, CREATE_NEW_CONSOLE, nullptr, nullptr, &si, &pi)) {
        CloseHandle(pi.hThread); process = pi.hProcess;
    } else {
        DWORD err = GetLastError();
        // Split "program arguments" and let the shell try.
        size_t a = line.find_first_not_of(L" \t"); if (a == std::wstring::npos) errBadCall();
        std::wstring prog, args;
        if (line[a] == L'"') { size_t e = line.find(L'"', a + 1); if (e == std::wstring::npos) e = line.size(); prog = line.substr(a + 1, e - a - 1); args = e < line.size() ? line.substr(e + 1) : L""; }
        else {
            // An unquoted path may hold spaces: prefer the longest part that exists.
            size_t e = line.size();
            while (GetFileAttributesW(line.substr(a, e - a).c_str()) == INVALID_FILE_ATTRIBUTES) { size_t s = line.rfind(L' ', e - 1); if (s == std::wstring::npos || s <= a) { e = std::wstring::npos; break; } e = s; }
            if (e == std::wstring::npos) { e = line.find(L' ', a); if (e == std::wstring::npos) e = line.size(); }
            prog = line.substr(a, e - a); args = line.substr(e);
        }
        SHELLEXECUTEINFOW sx; ZeroMemory(&sx, sizeof sx); sx.cbSize = sizeof sx;
        sx.fMask = SEE_MASK_NOCLOSEPROCESS | SEE_MASK_FLAG_NO_UI | SEE_MASK_NOASYNC;
        sx.lpFile = prog.c_str(); sx.lpParameters = args.empty() ? nullptr : args.c_str(); sx.nShow = hasStyle ? style : SW_SHOWNORMAL;
        if (!ShellExecuteExW(&sx)) { DWORD e2 = GetLastError(); raiseWin(e2 == ERROR_FILE_NOT_FOUND || e2 == ERROR_PATH_NOT_FOUND || !err ? ERROR_FILE_NOT_FOUND : e2, cmd); }
        process = sx.hProcess;
    }
    DWORD code = 0;
    if (wait && process) { pumpWait(process, INFINITE); GetExitCodeProcess(process, &code); }
    if (process) CloseHandle(process);
    return (int)code;
}

// ------------------------------------------------------------ registry
struct RegKey {
    HKEY h = nullptr;
    ~RegKey() { if (h) RegCloseKey(h); }
    LONG open(HKEY root, const std::wstring& sub, REGSAM access) { return RegOpenKeyExW(root, sub.c_str(), 0, access, &h); }
};
static void regSplit(const std::string& key, HKEY& root, std::wstring& sub, std::wstring& value) {
    static const struct { const char* name; HKEY h; } hives[] = {
        {"HKEY_CURRENT_USER",HKEY_CURRENT_USER},{"HKCU",HKEY_CURRENT_USER},{"HKEY_LOCAL_MACHINE",HKEY_LOCAL_MACHINE},{"HKLM",HKEY_LOCAL_MACHINE},
        {"HKEY_CLASSES_ROOT",HKEY_CLASSES_ROOT},{"HKCR",HKEY_CLASSES_ROOT},{"HKEY_USERS",HKEY_USERS},{"HKU",HKEY_USERS},
        {"HKEY_CURRENT_CONFIG",HKEY_CURRENT_CONFIG},{"HKCC",HKEY_CURRENT_CONFIG}};
    size_t bs = key.find('\\');
    std::string hive = foldCase(key.substr(0, bs), true), rest = bs == std::string::npos ? std::string() : key.substr(bs + 1);
    root = nullptr;
    for (auto& q : hives) if (hive == q.name) root = q.h;
    if (!root) raiseReg(ERROR_PATH_NOT_FOUND, "Invalid root in registry key", key);
    size_t last = rest.rfind('\\');
    sub = utf8ToWide(last == std::string::npos ? std::string() : rest.substr(0, last));
    value = utf8ToWide(last == std::string::npos ? rest : rest.substr(last + 1));     // empty: the key's default value
}
static bool regQuery(HKEY h, const std::wstring& name, DWORD& type, std::vector<BYTE>& data) {
    DWORD n = 0;
    if (RegQueryValueExW(h, name.c_str(), nullptr, &type, nullptr, &n) != ERROR_SUCCESS) return false;
    data.assign(n + 4, 0);
    if (RegQueryValueExW(h, name.c_str(), nullptr, &type, data.data(), &n) != ERROR_SUCCESS) return false;
    data.resize(n);
    return true;
}
static std::string regText(const std::vector<BYTE>& d) {
    size_t n = 0; const wchar_t* w = (const wchar_t*)d.data();
    while (n < d.size() / 2 && w[n]) ++n;                            // the text ends at the first NUL
    return wideToUtf8(w, n);
}
static Value regRead(const std::string& key) {
    HKEY root; std::wstring sub, name; regSplit(key, root, sub, name);
    RegKey k; DWORD type = 0; std::vector<BYTE> d;
    LONG r = k.open(root, sub, KEY_QUERY_VALUE);
    if (r == ERROR_SUCCESS && !regQuery(k.h, name, type, d)) { if (name.empty()) return Value::str(""); r = ERROR_FILE_NOT_FOUND; }      // the key is there, without a value of its own
    if (r != ERROR_SUCCESS) raiseReg(r == ERROR_ACCESS_DENIED ? r : (LONG)ERROR_FILE_NOT_FOUND, "Unable to open registry key", key);
    switch (type) {
        case REG_SZ: case REG_EXPAND_SZ: return Value::str(regText(d));   // %names% stay: ExpandEnvironmentStrings is there for that
        case REG_DWORD: { DWORD v = 0; std::memcpy(&v, d.data(), std::min(d.size(), sizeof v)); return Value::integer((int32_t)v); }
        case REG_QWORD: { long long v = 0; std::memcpy(&v, d.data(), std::min(d.size(), sizeof v)); return Value::big(v); }
        case REG_MULTI_SZ: {
            std::vector<Value> v; size_t n = d.size() / 2, i = 0; const wchar_t* w = (const wchar_t*)d.data();
            while (i < n && w[i]) { size_t e = i; while (e < n && w[e]) ++e; v.push_back(Value::str(wideToUtf8(w + i, e - i))); i = e + 1; }
            return makeArray(std::move(v));
        }
        default: { std::vector<Value> v; for (BYTE x : d) v.push_back(Value::byteVal(x)); return makeArray(std::move(v)); }
    }
}
static void regWrite(const std::string& key, const Value& v, const std::string& type0) {
    HKEY root; std::wstring sub, name; regSplit(key, root, sub, name);
    std::string type = foldCase(type0, true);
    DWORD ty; std::vector<BYTE> d;
    auto text = [&](const std::string& s) { std::wstring w = utf8ToWide(s); const BYTE* p = (const BYTE*)w.c_str(); d.insert(d.end(), p, p + (w.size() + 1) * 2); };
    if (type.empty() || type == "REG_SZ") { ty = REG_SZ; text(shellText(v)); }
    else if (type == "REG_EXPAND_SZ") { ty = REG_EXPAND_SZ; text(shellText(v)); }
    else if (type == "REG_DWORD") { ty = REG_DWORD; if (v.isNull()) errMismatch(); int32_t n = v.toLong(); d.assign((BYTE*)&n, (BYTE*)&n + 4); }
    else if (type == "REG_QWORD") { ty = REG_QWORD; if (v.isNull()) errMismatch(); long long n = v.toI64(); d.assign((BYTE*)&n, (BYTE*)&n + 8); }
    else if (type == "REG_BINARY") {
        ty = REG_BINARY;
        if (v.isArray()) for (const Value& x : v.arr()->data) d.push_back((BYTE)x.toI64());
        else if (v.type != Value::Type::Int) errMismatch();
        else { const int32_t n = v.i; d.assign((BYTE*)&n, (BYTE*)&n + (v.isub == Value::ISub::Byte ? 1 : v.isub == Value::ISub::Integer ? 2 : 4)); }      // as many bytes as the number has
    } else if (type == "REG_MULTI_SZ" && v.isArray()) {
        ty = REG_MULTI_SZ;
        for (const Value& x : v.arr()->data) text(x.toStr());
        d.push_back(0); d.push_back(0);
    } else errBadCall();
    RegKey k;
    LONG r = RegCreateKeyExW(root, sub.c_str(), 0, nullptr, 0, KEY_SET_VALUE, nullptr, &k.h, nullptr);
    if (r == ERROR_SUCCESS) r = RegSetValueExW(k.h, name.c_str(), 0, ty, d.data(), (DWORD)d.size());
    if (r != ERROR_SUCCESS) raiseReg(r, "Unable to write registry key", key);
}
static void regDelete(const std::string& key) {
    HKEY root; std::wstring sub, name; regSplit(key, root, sub, name);
    LONG r;
    if (!key.empty() && key.back() == '\\') r = sub.empty() ? ERROR_ACCESS_DENIED : RegDeleteKeyW(root, sub.c_str());   // "...\key\" is the key itself
    else { RegKey k; r = k.open(root, sub, KEY_SET_VALUE); if (r == ERROR_SUCCESS) r = RegDeleteValueW(k.h, name.c_str()); }
    if (r != ERROR_SUCCESS) raiseReg(r, "Unable to remove registry key", key);
}

// ------------------------------------------------------------ environment
static bool envKey(const std::string& scope, HKEY& root, const wchar_t*& sub) {
    if (scope == "user")     { root = HKEY_CURRENT_USER;  sub = L"Environment"; return true; }
    if (scope == "volatile") { root = HKEY_CURRENT_USER;  sub = L"Volatile Environment"; return true; }
    if (scope == "system")   { root = HKEY_LOCAL_MACHINE; sub = L"SYSTEM\\CurrentControlSet\\Control\\Session Manager\\Environment"; return true; }
    return false;                                                    // "process"
}
static bool envGet(const std::string& scope, const std::string& name, std::string& out) {
    HKEY root; const wchar_t* sub; std::wstring w = utf8ToWide(name);
    if (envKey(scope, root, sub)) {
        RegKey k; DWORD type; std::vector<BYTE> d;
        if (k.open(root, sub, KEY_QUERY_VALUE) != ERROR_SUCCESS || !regQuery(k.h, w, type, d)) return false;
        out = regText(d);
        return true;
    }
    SetLastError(0);
    DWORD n = GetEnvironmentVariableW(w.c_str(), nullptr, 0);
    if (!n) return GetLastError() != ERROR_ENVVAR_NOT_FOUND && !w.empty();
    std::wstring b(n, L'\0');
    b.resize(GetEnvironmentVariableW(w.c_str(), &b[0], n));
    out = wideToUtf8(b.data(), b.size());
    return true;
}
static void envSet(const std::string& scope, const std::string& name, const std::string* value) {
    HKEY root; const wchar_t* sub; std::wstring w = utf8ToWide(name);
    if (!envKey(scope, root, sub)) { SetEnvironmentVariableW(w.c_str(), value ? utf8ToWide(*value).c_str() : nullptr); return; }
    RegKey k; LONG r = k.open(root, sub, KEY_SET_VALUE);
    if (r == ERROR_SUCCESS) {
        if (value) { std::wstring v = utf8ToWide(*value); r = RegSetValueExW(k.h, w.c_str(), 0, v.find(L'%') == std::wstring::npos ? REG_SZ : REG_EXPAND_SZ, (const BYTE*)v.c_str(), (DWORD)((v.size() + 1) * 2)); }
        else r = RegDeleteValueW(k.h, w.c_str());
    }
    if (r != ERROR_SUCCESS) raiseWin((DWORD)r, name);
    DWORD_PTR done; SendMessageTimeoutW(HWND_BROADCAST, WM_SETTINGCHANGE, 0, (LPARAM)L"Environment", SMTO_ABORTIFHUNG, 1000, &done);
}
static std::vector<std::string> envAll(const std::string& scope) {
    std::vector<std::string> v; HKEY root; const wchar_t* sub;
    if (envKey(scope, root, sub)) {
        RegKey k; if (k.open(root, sub, KEY_QUERY_VALUE) != ERROR_SUCCESS) return v;
        for (DWORD i = 0; ; ++i) {
            wchar_t nm[512]; DWORD n = 512;
            if (RegEnumValueW(k.h, i, nm, &n, nullptr, nullptr, nullptr, nullptr) != ERROR_SUCCESS) return v;
            std::string name = wideToUtf8(nm, n), val; envGet(scope, name, val);
            v.push_back(name + "=" + val);
        }
    }
    LPWCH env = GetEnvironmentStringsW();
    if (!env) return v;
    for (LPWCH p = env; *p; p += wcslen(p) + 1) if (*p != L'=') v.push_back(wideToUtf8(p));     // not the "=C:=..." entries
    FreeEnvironmentStringsW(env);
    return v;
}

// ------------------------------------------------------------ folders, shortcuts, windows
static const struct { const char* name; int id; } kFolders[] = {
    {"AllUsersDesktop",CSIDL_COMMON_DESKTOPDIRECTORY},{"AllUsersStartMenu",CSIDL_COMMON_STARTMENU},{"AllUsersPrograms",CSIDL_COMMON_PROGRAMS},
    {"AllUsersStartup",CSIDL_COMMON_STARTUP},{"Desktop",CSIDL_DESKTOPDIRECTORY},{"AppData",CSIDL_APPDATA},{"PrintHood",CSIDL_PRINTHOOD},
    {"Templates",CSIDL_TEMPLATES},{"Fonts",CSIDL_FONTS},{"NetHood",CSIDL_NETHOOD},{"Desktop",CSIDL_DESKTOPDIRECTORY},{"StartMenu",CSIDL_STARTMENU},{"SendTo",CSIDL_SENDTO},
    {"Recent",CSIDL_RECENT},{"Startup",CSIDL_STARTUP},{"Favorites",CSIDL_FAVORITES},{"MyDocuments",CSIDL_PERSONAL},{"Programs",CSIDL_PROGRAMS},
    {"Personal",CSIDL_PERSONAL},{"Windows",CSIDL_WINDOWS},{"System",CSIDL_SYSTEM}};       // these three only by name, WScript.Shell does not have them
static std::vector<std::string> specialFolderNames() { std::vector<std::string> v; for (auto& f : kFolders) v.push_back(f.name); v.resize(v.size() - 3); return v; }
static std::string specialFolder(const std::string& name) {
    int id = -1; std::string n = toLower(name);
    for (auto& f : kFolders) if (toLower(f.name) == n) id = f.id;
    wchar_t p[MAX_PATH] = {0};
    if (id < 0 || SHGetFolderPathW(nullptr, id, nullptr, 0, p) != S_OK) return std::string();
    return realPath(wideToUtf8(p));
}
// CreateShortcut: a .lnk file, or a .url file holding a web address. An existing
// file is read first, so saving it keeps everything the script did not touch.
struct ShortcutObject : IObject {
    std::string file, address; bool url;
    IShellLinkW* link = nullptr; IPersistFile* disk = nullptr;
    explicit ShortcutObject(const std::string& p) : file(path::absolute(p)) {
        std::string e = toLower(path::extension(file));
        if (e != "lnk" && e != "url") throw AmberError((long)DISP_E_EXCEPTION, "The shortcut pathname must end with .lnk or .url", "WshShell.CreateShortcut");
        url = e == "url";
        if (url) {
            wchar_t b[2100] = {0};
            if (isFile(file)) { GetPrivateProfileStringW(L"InternetShortcut", L"URL", L"", b, 2100, utf8ToWide(file).c_str()); address = wideToUtf8(b); }
            return;
        }
        if (SUCCEEDED(CoCreateInstance(CLSID_ShellLink, nullptr, CLSCTX_INPROC_SERVER, IID_IShellLinkW, (void**)&link)) &&
            FAILED(link->QueryInterface(IID_IPersistFile, (void**)&disk))) { link->Release(); link = nullptr; }
        if (!link) raiseErr(429, "Can't create a shell link");
        if (isFile(file)) disk->Load(utf8ToWide(file).c_str(), STGM_READ);
    }
    ShortcutObject(const ShortcutObject&) = delete;
    ShortcutObject& operator=(const ShortcutObject&) = delete;
    ~ShortcutObject() override { if (disk) disk->Release(); if (link) link->Release(); }
    std::string typeName() const override { return url ? "IWshURLShortcut" : "IWshShortcut"; }
    bool tryDefault(Interpreter&, Value& out) override { out = Value::str(file); return true; }
    static std::string hotkeyText(WORD hk) {
        std::string s; BYTE m = HIBYTE(hk), v = LOBYTE(hk);
        if (!v) return s;
        if (m & HOTKEYF_ALT) s += "Alt+";
        if (m & HOTKEYF_CONTROL) s += "Ctrl+";
        if (m & HOTKEYF_SHIFT) s += "Shift+";
        return s + (v >= VK_F1 && v <= VK_F24 ? "F" + std::to_string(v - VK_F1 + 1) : std::string(1, (char)v));
    }
    static WORD hotkeyCode(const std::string& t) {
        BYTE m = 0, v = 0; std::string s = foldCase(t, true), w;
        for (size_t i = 0; i <= s.size(); ++i) {
            if (i < s.size() && s[i] != '+') { if (s[i] != ' ') w += s[i]; continue; }
            if (w == "CTRL" || w == "CONTROL") m |= HOTKEYF_CONTROL; else if (w == "ALT") m |= HOTKEYF_ALT; else if (w == "SHIFT") m |= HOTKEYF_SHIFT;
            else if (w.size() == 1) v = (BYTE)w[0];
            else if (w.size() > 1 && w[0] == 'F' && std::atoi(w.c_str() + 1) >= 1 && std::atoi(w.c_str() + 1) <= 24) v = (BYTE)(VK_F1 + std::atoi(w.c_str() + 1) - 1);
            else if (!w.empty()) errBadCall();
            w.clear();
        }
        return MAKEWORD(v, m);
    }
    void save() {
        std::string dir = path::parent(file);
        if (!dir.empty() && !isFolder(dir)) throw AmberError((long)(int32_t)HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND), "Unable to save shortcut '" + file + "'", "WshShortcut.Save");
        std::wstring name = utf8ToWide(file);
        if (url ? !WritePrivateProfileStringW(L"InternetShortcut", L"URL", utf8ToWide(address).c_str(), name.c_str()) : FAILED(disk->Save(name.c_str(), TRUE)))
            raiseErr(70, "Unable to save shortcut '" + file + "'");
    }
    Value get(Interpreter&, const std::string& name, Args&) override {
        std::string n = toLower(name);
        if (n == "fullname" || n == "shortcutpath" || n.empty()) return Value::str(file);
        if (n == "save")               { save(); return Value::empty(); }
        if (n == "targetpath" && url)  return Value::str(address);
        if (url) errMember(name);
        wchar_t b[2100] = {0}; int k = 0; WORD hk = 0;
        auto text = [&](HRESULT hr) { return SUCCEEDED(hr) ? wideToUtf8(b) : std::string(); };
        if (n == "targetpath")       return Value::str(text(link->GetPath(b, 2100, nullptr, 0)));
        if (n == "arguments")        return Value::str(text(link->GetArguments(b, 2100)));
        if (n == "workingdirectory") return Value::str(text(link->GetWorkingDirectory(b, 2100)));
        if (n == "description")      return Value::str(text(link->GetDescription(b, 2100)));
        if (n == "iconlocation")     { std::string f = text(link->GetIconLocation(b, 2100, &k)); return Value::str(f + "," + std::to_string(k)); }
        if (n == "windowstyle")      { k = SW_SHOWNORMAL; link->GetShowCmd(&k); return Value::integer(k); }
        if (n == "hotkey")           return Value::str(SUCCEEDED(link->GetHotkey(&hk)) ? hotkeyText(hk) : std::string());
        errMember(name);
    }
    void set(Interpreter&, const std::string& name, Args&, const Value& v, bool) override {
        std::string n = toLower(name);
        if (url) { if (n != "targetpath") errMember(name); address = shellText(v); return; }
        HRESULT hr;
        if (n == "windowstyle")   hr = link->SetShowCmd(v.toLong());
        else if (n == "hotkey")   hr = link->SetHotkey(hotkeyCode(notNull(v).toStr()));
        else if (n == "iconlocation") {                                // "file,index"
            std::string s = shellText(v); size_t c = s.rfind(','); int k = 0;
            if (c != std::string::npos && s.find_first_not_of("-0123456789 ", c + 1) == std::string::npos) { k = std::atoi(s.c_str() + c + 1); s.resize(c); }
            hr = link->SetIconLocation(utf8ToWide(s).c_str(), k);
        } else {
            std::wstring w = utf8ToWide(shellText(v));
            if (n == "targetpath")            hr = link->SetPath(w.c_str());
            else if (n == "arguments")        hr = link->SetArguments(w.c_str());
            else if (n == "workingdirectory") hr = link->SetWorkingDirectory(w.c_str());
            else if (n == "description")      hr = link->SetDescription(w.c_str());
            else if (n == "relativepath")     hr = link->SetRelativePath(w.c_str(), 0);
            else errMember(name);
        }
        if (FAILED(hr)) errBadCall();
    }
};
static ObjectPtr makeShortcut(const std::string& p) { return std::make_shared<ShortcutObject>(p); }

// AppActivate: by process id, or by title -- the exact one first, then a title
// that begins with the text, ends with it, or holds it.
struct WindowSearch { std::string want; DWORD pid; HWND hit[4]; };
static BOOL CALLBACK windowSearch(HWND h, LPARAM lp) {
    WindowSearch& s = *(WindowSearch*)lp;
    if (!IsWindowVisible(h)) return TRUE;
    if (s.pid) { DWORD p = 0; GetWindowThreadProcessId(h, &p); if (p == s.pid && !GetWindow(h, GW_OWNER)) { s.hit[0] = h; return FALSE; } return TRUE; }
    wchar_t b[1024]; int n = GetWindowTextW(h, b, 1024);
    if (n <= 0) return TRUE;
    std::string t = foldCase(wideToUtf8(b, (size_t)n), false);
    size_t at = t.find(s.want);
    int rank = t == s.want ? 0 : at == 0 ? 1 : at == std::string::npos ? -1 : t.size() >= s.want.size() && t.compare(t.size() - s.want.size(), s.want.size(), s.want) == 0 ? 2 : 3;
    if (rank >= 0 && !s.hit[rank]) s.hit[rank] = h;
    return rank != 0;
}
static bool appActivate(const Value& target) {
    WindowSearch s; ZeroMemory(s.hit, sizeof s.hit); s.pid = 0;
    if (target.isIntish() && !target.isEmpty()) s.pid = (DWORD)target.toI64(); else s.want = foldCase(target.toStr(), false);
    if (!s.pid && s.want.empty()) return false;
    EnumWindows(windowSearch, (LPARAM)&s);
    HWND h = nullptr; for (HWND x : s.hit) if (!h) h = x;
    if (!h) return false;
    if (IsIconic(h)) ShowWindow(h, SW_RESTORE);
    if (SetForegroundWindow(h)) return true;
    // Windows refuses this to a background process unless a key was just pressed.
    keybd_event(VK_MENU, 0, 0, 0); keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, 0);
    return SetForegroundWindow(h) != 0;
}
static bool logEvent(int type, const std::string& text) {
    HANDLE h = RegisterEventSourceW(nullptr, L"Amber"); if (!h) return false;
    static const WORD kinds[] = {EVENTLOG_SUCCESS, EVENTLOG_ERROR_TYPE, EVENTLOG_WARNING_TYPE, 0, EVENTLOG_INFORMATION_TYPE};
    WORD k = type == 8 ? EVENTLOG_AUDIT_SUCCESS : type == 16 ? EVENTLOG_AUDIT_FAILURE : type >= 0 && type <= 4 ? kinds[type] : (WORD)EVENTLOG_INFORMATION_TYPE;
    std::wstring w = utf8ToWide(text); LPCWSTR p = w.c_str();
    BOOL ok = ReportEventW(h, k, 0, 0, nullptr, 1, 0, &p, nullptr);
    DeregisterEventSource(h);
    return ok != 0;
}

// ------------------------------------------------------------ files
static bool samePath(const std::string& a, const std::string& b) {
    BY_HANDLE_FILE_INFORMATION i[2]; const std::string* p[2] = {&a, &b};
    for (int k = 0; k < 2; ++k) {
        HANDLE h = CreateFileW(utf8ToWide(*p[k]).c_str(), 0, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, nullptr);
        if (h == INVALID_HANDLE_VALUE) return false;
        BOOL ok = GetFileInformationByHandle(h, &i[k]); CloseHandle(h);
        if (!ok) return false;
    }
    return i[0].dwVolumeSerialNumber == i[1].dwVolumeSerialNumber && i[0].nFileIndexHigh == i[1].nFileIndexHigh && i[0].nFileIndexLow == i[1].nFileIndexLow;
}
static std::error_code result(BOOL ok) { return ok ? std::error_code() : std::error_code((int)GetLastError(), std::system_category()); }
static std::error_code copyOneFile(const std::string& from, const std::string& to) { return result(CopyFileW(utf8ToWide(from).c_str(), utf8ToWide(to).c_str(), FALSE)); }   // keeps the date and attributes
static std::error_code moveItem(const std::string& from, const std::string& to) { return result(MoveFileExW(utf8ToWide(from).c_str(), utf8ToWide(to).c_str(), MOVEFILE_COPY_ALLOWED)); }
static std::error_code makeOneFolder(const std::string& p) { return result(CreateDirectoryW(utf8ToWide(p).c_str(), nullptr)); }
static std::error_code removeItem(const std::string& p, bool dir) { std::wstring w = utf8ToWide(p); return result(dir ? RemoveDirectoryW(w.c_str()) : DeleteFileW(w.c_str())); }
static bool findItem(const std::wstring& p, WIN32_FIND_DATAW& d) { HANDLE h = FindFirstFileW(p.c_str(), &d); if (h != INVALID_HANDLE_VALUE) FindClose(h); return h != INVALID_HANDLE_VALUE; }
static int itemKind(const std::string& p) {
    std::wstring w = utf8ToWide(p); WIN32_FIND_DATAW d;
    DWORD a = GetFileAttributesW(w.c_str());
    if (a == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_SHARING_VIOLATION && findItem(w, d)) a = d.dwFileAttributes;    // the page file, for one
    return a == INVALID_FILE_ATTRIBUTES ? 0 : (a & FILE_ATTRIBUTE_DIRECTORY) ? 2 : 1;
}
static bool isBadName(const std::string& p) { return GetFileAttributesW(utf8ToWide(p).c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_INVALID_NAME; }
// A reparse point that stands for something elsewhere; OneDrive's own kind does not count.
static bool standsFor(const WIN32_FIND_DATAW& d) { return (d.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) && (d.dwReserved0 & 0x20000000); }
static bool isLink(const std::string& p) { WIN32_FIND_DATAW d; return findItem(utf8ToWide(p), d) && standsFor(d); }
static std::error_code listFolder(const std::string& dir, std::vector<DirItem>& out) {
    WIN32_FIND_DATAW d;
    HANDLE h = FindFirstFileW(utf8ToWide(path::join(dir, "*")).c_str(), &d);
    if (h == INVALID_HANDLE_VALUE) return result(GetLastError() == ERROR_FILE_NOT_FOUND);           // an empty drive
    do {
        if (!wcscmp(d.cFileName, L".") || !wcscmp(d.cFileName, L"..")) continue;
        DirItem i;
        i.name = wideToUtf8(d.cFileName); i.dir = (d.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0; i.link = standsFor(d);
        i.size = d.nFileSizeHigh * 4294967296.0 + d.nFileSizeLow;
        out.push_back(std::move(i));
    } while (FindNextFileW(h, &d));
    std::error_code ec = result(GetLastError() == ERROR_NO_MORE_FILES);
    FindClose(h);
    return ec;
}
static FILE* openForWriting(const std::string& p, bool append) { return _wfsopen(utf8ToWide(p).c_str(), append ? L"ab" : L"wb", _SH_DENYWR); }
static FILE* openForReading(const std::string& p) { return _wfsopen(utf8ToWide(p).c_str(), L"rb", _SH_DENYNO); }
static std::string nameOnDisk(const std::string& p) {                // a short name such as progra~1 stays as it is
    const std::string name = path::fileName(p); WIN32_FIND_DATAW d;
    if (name.find_first_of("*?") != std::string::npos || !findItem(utf8ToWide(p), d)) return name;
    const std::string s = wideToUtf8(d.cFileName);
    return foldCase(s, false) == foldCase(name, false) ? s : name;
}
static void setCurrentFolder(const std::string& p) {
    if (SetCurrentDirectoryW(utf8ToWide(p).c_str())) return;
    const DWORD e = GetLastError();
    throw AmberError((long)(int32_t)HRESULT_FROM_WIN32(e), osError((long)e) + ": '" + p + "'", "WshShell.CurrentDirectory");
}
static double fileSize(const std::string& p) {
    WIN32_FILE_ATTRIBUTE_DATA d;
    return GetFileAttributesExW(utf8ToWide(p).c_str(), GetFileExInfoStandard, &d) ? d.nFileSizeHigh * 4294967296.0 + d.nFileSizeLow : 0;
}
static bool toLocalSerial(const FILETIME& ft, double& out) {
    SYSTEMTIME u, l;
    if (!FileTimeToSystemTime(&ft, &u) || !SystemTimeToTzSpecificLocalTime(nullptr, &u, &l) || l.wYear < 100) return false;
    out = makeSerial(l.wYear, l.wMonth, l.wDay, l.wHour * 3600L + l.wMinute * 60L + l.wSecond);
    return true;
}
static bool fileTimes(const std::string& p, double t[3]) {
    WIN32_FILE_ATTRIBUTE_DATA d;
    if (!GetFileAttributesExW(utf8ToWide(p).c_str(), GetFileExInfoStandard, &d)) return false;
    t[0] = t[1] = t[2] = 0;
    toLocalSerial(d.ftCreationTime, t[0]); toLocalSerial(d.ftLastAccessTime, t[1]);
    return toLocalSerial(d.ftLastWriteTime, t[2]);
}
static long fileAttributes(const std::string& p) {
    DWORD a = GetFileAttributesW(utf8ToWide(p).c_str());
    return a == INVALID_FILE_ATTRIBUTES ? 0 : (long)(a & (1 | 2 | 4 | 16 | 32 | 1024 | 2048));
}
static void setFileAttributes(const std::string& p, long attr) {
    std::wstring w = utf8ToWide(p); DWORD a = GetFileAttributesW(w.c_str());
    if (a == INVALID_FILE_ATTRIBUTES) noFile(p);
    DWORD n = (a & ~(DWORD)39) | ((DWORD)attr & 39);                 // read-only, hidden, system, archive
    if (!SetFileAttributesW(w.c_str(), n ? n : FILE_ATTRIBUTE_NORMAL)) raiseErr(70, "Permission denied: '" + p + "'");
}
static std::string fileTypeName(const std::string& p, bool dir) {
    SHFILEINFOW i; ZeroMemory(&i, sizeof i);
    SHGetFileInfoW(utf8ToWide(p).c_str(), dir ? FILE_ATTRIBUTE_DIRECTORY : FILE_ATTRIBUTE_NORMAL, &i, sizeof i, SHGFI_TYPENAME | SHGFI_USEFILEATTRIBUTES);
    if (i.szTypeName[0]) return wideToUtf8(i.szTypeName);
    std::string e = foldCase(path::extension(p), true); return dir ? "File folder" : e.empty() ? "File" : e + " File";
}
static std::string shortPath(const std::string& p) {
    wchar_t b[1024]; DWORD n = GetShortPathNameW(utf8ToWide(p).c_str(), b, 1024);
    return n && n < 1024 ? wideToUtf8(b, n) : p;
}
static std::string fileVersion(const std::string& p) {               // version.dll, loaded on demand
    HMODULE m = LoadLibraryW(L"version.dll"); if (!m) return std::string();
    typedef DWORD (WINAPI *SizeFn)(LPCWSTR, LPDWORD); typedef BOOL (WINAPI *InfoFn)(LPCWSTR, DWORD, DWORD, LPVOID); typedef BOOL (WINAPI *QueryFn)(LPCVOID, LPCWSTR, LPVOID*, PUINT);
    SizeFn size = (SizeFn)(void*)GetProcAddress(m, "GetFileVersionInfoSizeW"); InfoFn info = (InfoFn)(void*)GetProcAddress(m, "GetFileVersionInfoW"); QueryFn query = (QueryFn)(void*)GetProcAddress(m, "VerQueryValueW");
    std::string out; std::wstring w = utf8ToWide(p); DWORD dummy, n = size && info && query ? size(w.c_str(), &dummy) : 0;
    if (n) {
        std::vector<BYTE> b(n); VS_FIXEDFILEINFO* f = nullptr; UINT len = 0;
        if (info(w.c_str(), 0, n, b.data()) && query(b.data(), L"\\", (void**)&f, &len) && f)
            out = std::to_string(HIWORD(f->dwFileVersionMS)) + "." + std::to_string(LOWORD(f->dwFileVersionMS)) + "." + std::to_string(HIWORD(f->dwFileVersionLS)) + "." + std::to_string(LOWORD(f->dwFileVersionLS));
    }
    FreeLibrary(m);
    return out;
}
static std::string windowsFolder(int which) {
    wchar_t b[MAX_PATH + 1] = {0};
    if (which == 0) GetWindowsDirectoryW(b, MAX_PATH); else if (which == 1) GetSystemDirectoryW(b, MAX_PATH); else GetTempPathW(MAX_PATH, b);
    return path::trimmed(wideToUtf8(b));
}
static DriveInfo driveInfo(const std::string& root) {
    DriveInfo d; std::wstring w = utf8ToWide(root); UINT t = GetDriveTypeW(w.c_str());
    d.exists = t > DRIVE_NO_ROOT_DIR;
    d.type = t == DRIVE_REMOVABLE ? 1 : t == DRIVE_FIXED ? 2 : t == DRIVE_REMOTE ? 3 : t == DRIVE_CDROM ? 4 : t == DRIVE_RAMDISK ? 5 : 0;
    if (!d.exists) return d;
    UINT old = SetErrorMode(SEM_FAILCRITICALERRORS);                 // no "insert a disk" box
    wchar_t label[MAX_PATH] = {0}, fsn[MAX_PATH] = {0}; DWORD serial = 0; ULARGE_INTEGER user, total, all;
    if (GetVolumeInformationW(w.c_str(), label, MAX_PATH, &serial, nullptr, nullptr, fsn, MAX_PATH)) { d.ready = true; d.label = wideToUtf8(label); d.fsName = wideToUtf8(fsn); d.serial = (long)serial; }
    if (GetDiskFreeSpaceExW(w.c_str(), &user, &total, &all)) { d.freeUser = (double)user.QuadPart; d.total = (double)total.QuadPart; d.freeAll = (double)all.QuadPart; }
    SetErrorMode(old);
    if (t == DRIVE_REMOTE && root.size() == 3) {
        typedef DWORD (WINAPI *ConnFn)(LPCWSTR, LPWSTR, LPDWORD); HMODULE m = LoadLibraryW(L"mpr.dll");
        ConnFn conn = m ? (ConnFn)(void*)GetProcAddress(m, "WNetGetConnectionW") : nullptr; wchar_t b[1024]; DWORD n = 1024;
        if (conn && conn(w.substr(0, 2).c_str(), b, &n) == 0) d.share = wideToUtf8(b);
        if (m) FreeLibrary(m);
    }
    return d;
}
static std::vector<std::string> driveRoots() { std::vector<std::string> v; DWORD m = GetLogicalDrives(); for (int k = 0; k < 26; ++k) if (m >> k & 1) v.push_back(std::string(1, (char)('A' + k)) + ":\\"); return v; }
static bool setVolumeLabel(const std::string& root, const std::string& label) { return SetVolumeLabelW(utf8ToWide(root).c_str(), utf8ToWide(label).c_str()) != 0; }

// =============================================================== COM / ActiveX
static const HRESULT kReported = (HRESULT)0x80020101;                // SCRIPT_E_REPORTED: a script went wrong and the user knows
[[noreturn]] static void raiseHr(HRESULT hr, const std::string& what, EXCEPINFO* ei = nullptr) {
    std::string desc, src;
    if (ei) {
        if (hr == DISP_E_EXCEPTION) {
            if (ei->pfnDeferredFillIn) { ei->pfnDeferredFillIn(ei); ei->pfnDeferredFillIn = nullptr; }
            hr = ei->scode ? ei->scode : ei->wCode ? (HRESULT)(0x800A0000u | ei->wCode) : E_FAIL;
            desc = bstrToUtf8(ei->bstrDescription); src = bstrToUtf8(ei->bstrSource);
        }
        SysFreeString(ei->bstrDescription); SysFreeString(ei->bstrSource); SysFreeString(ei->bstrHelpFile);
    }
    long n = errorNumber((long)hr);
    if (desc.empty()) {
        desc = standardError(n);
        if (desc == "Unknown runtime error") { std::string t = osError((long)hr); if (!t.empty()) desc = t; }
        if (!what.empty()) desc += ": '" + what + "'";
    }
    AmberError e(n, desc, src.empty() ? "Amber runtime error" : src);
    e.shown = hr == kReported;
    throw e;
}
static Interpreter* g_interp = nullptr;                              // for calls coming in from COM

// A native object or function reference handed to COM: GetRef("handler") as an
// event handler, a script class instance passed to an application, ...
static const GUID IID_AmberShim = {0x6b1f3c52, 0x9d0e, 0x4b57, {0x8c, 0x11, 0x52, 0xa7, 0x0e, 0x6d, 0x41, 0x93}};
static Value fromVariant(const VARIANT& v);
static void toVariant(const Value& val, VARIANT& out);
struct Shim final : IDispatch {
    LONG refs = 1; ObjectPtr obj; std::vector<std::string> names;
    explicit Shim(ObjectPtr o) : obj(std::move(o)) {}
    virtual ~Shim() = default;
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** out) override {
        if (!out) return E_POINTER;
        *out = nullptr;
        if (IsEqualIID(iid, IID_IUnknown) || IsEqualIID(iid, IID_IDispatch) || IsEqualIID(iid, IID_AmberShim)) { *out = static_cast<IDispatch*>(this); AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return (ULONG)InterlockedIncrement(&refs); }
    ULONG STDMETHODCALLTYPE Release() override { LONG n = InterlockedDecrement(&refs); if (!n) delete this; return (ULONG)n; }
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* n) override { if (n) *n = 0; return S_OK; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo** t) override { if (t) *t = nullptr; return DISP_E_BADINDEX; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR* nm, UINT n, LCID, DISPID* id) override {
        if (!n || !nm || !id) return E_INVALIDARG;
        std::string s = wideToUtf8(nm[0]);
        size_t k = 0; while (k < names.size() && toLower(names[k]) != toLower(s)) ++k;
        if (k == names.size()) names.push_back(s);
        id[0] = (DISPID)k + 1;
        for (UINT j = 1; j < n; ++j) id[j] = DISPID_UNKNOWN;
        return n > 1 ? DISP_E_UNKNOWNNAME : S_OK;
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID id, REFIID, LCID, WORD flags, DISPPARAMS* dp, VARIANT* res, EXCEPINFO* ei, UINT*) override {
        if (res) VariantInit(res);
        if (!g_interp || (id != DISPID_VALUE && (id < 1 || (size_t)id > names.size()))) return DISP_E_MEMBERNOTFOUND;
        std::string name = id == DISPID_VALUE ? std::string() : names[(size_t)id - 1];
        ObjectPtr hold = obj;
        try {
            Args a;
            for (UINT k = dp ? dp->cArgs : 0; k-- > 0; ) a.push_back(fromVariant(dp->rgvarg[k]));
            if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
                if (a.empty()) return DISP_E_BADPARAMCOUNT;
                Value v = a.back(); a.pop_back();
                hold->set(*g_interp, name, a, v, (flags & DISPATCH_PROPERTYPUTREF) != 0);
                return S_OK;
            }
            // Event sources pass arguments a handler may not declare; drop those.
            if (auto* f = dynamic_cast<FuncRefObject*>(hold.get())) if (f->proc && a.size() > f->proc->params.size()) a.resize(f->proc->params.size());
            Value r;
            if (name.empty() && a.empty() && !dynamic_cast<FuncRefObject*>(hold.get())) { if (!hold->tryDefault(*g_interp, r)) return DISP_E_MEMBERNOTFOUND; }
            else r = hold->get(*g_interp, name, a);
            if (res) toVariant(r, *res);
            return S_OK;
        }
        catch (AmberError& e) {
            if (e.shown) return kReported;
            if (e.number == 438) return DISP_E_MEMBERNOTFOUND;
            if (ei) {
                ZeroMemory(ei, sizeof *ei);
                ei->scode = (e.number & 0xFFFF0000L) ? (SCODE)e.number : (SCODE)(0x800A0000u | (unsigned)e.number);
                ei->bstrDescription = SysAllocString(utf8ToWide(e.description).c_str());
                ei->bstrSource = SysAllocString(utf8ToWide(e.source).c_str());
            }
            return DISP_E_EXCEPTION;
        }
        catch (QuitSignal& q) { g_interp->quitPending = true; g_interp->quitCode = q.code; g_interp->quitting = false; return S_OK; }
        catch (...) { return E_FAIL; }
    }
};

struct ComObject : IObject {
    IDispatch* disp;
    // Thin accessor objects (Illustrator's CharacterAttributes, ...) are only valid
    // while the object they came from is alive, so every child holds its parent.
    std::shared_ptr<IObject> parentRef;
    std::unordered_map<std::string, DISPID> ids;
    explicit ComObject(IDispatch* d) : disp(d) { disp->AddRef(); }
    ~ComObject() override { disp->Release(); }
    bool isComRef() const override { return true; }
    bool byRefArgs() const override { return true; }
    bool takesObjects() const override { return true; }              // an event property wants the object

    static std::string docName(ITypeInfo* ti) {
        BSTR nm = nullptr;
        if (FAILED(ti->GetDocumentation(MEMBERID_NIL, &nm, nullptr, nullptr, nullptr))) return std::string();
        std::string s = bstrToUtf8(nm); SysFreeString(nm); return s;
    }
    std::string typeName() const override {
        // VBScript shows the class -- "FileSystemObject" -- where GetTypeInfo gives
        // the interface, "IFileSystem3". Ask for the class first.
        std::string s; IProvideClassInfo* pci = nullptr; ITypeInfo* ti = nullptr;
        if (SUCCEEDED(disp->QueryInterface(IID_IProvideClassInfo, (void**)&pci)) && pci) {
            if (SUCCEEDED(pci->GetClassInfo(&ti)) && ti) { s = docName(ti); ti->Release(); }
            pci->Release();
        }
        if (!s.empty()) return s;
        ti = nullptr;
        if (SUCCEEDED(disp->GetTypeInfo(0, LOCALE_USER_DEFAULT, &ti)) && ti) { s = docName(ti); ti->Release(); }
        if (s.size() > 1 && s[0] == '_') s.erase(0, 1);              // _Recordset
        return s.empty() ? "Object" : s;
    }
    Value attach(Value v) {                                          // give a child a strong reference back to us
        if (!v.isObject() || !v.ref || v.obj() == this || !v.obj()->isComRef()) return v;
        auto* child = static_cast<ComObject*>(v.obj());
        if (child->disp != disp) child->parentRef = shared_from_this();
        return v;
    }
    bool find(const std::string& name, DISPID& id) {
        if (name.empty()) { id = DISPID_VALUE; return true; }
        std::string low = toLower(name);
        auto it = ids.find(low);
        if (it != ids.end()) { id = it->second; return true; }
        std::wstring w = utf8ToWide(name); LPOLESTR p = &w[0];
        if (FAILED(disp->GetIDsOfNames(IID_NULL, &p, 1, LOCALE_USER_DEFAULT, &id))) return false;
        ids[low] = id;
        return true;
    }
    // Variables are passed ByRef, as VBScript does, so methods with output
    // parameters (StdRegProv.EnumKey and the like) work.
    HRESULT call(DISPID id, WORD flags, Args& a, const Value* put, bool byRef, Value& result, EXCEPINFO& ei) {
        size_t n = a.size(), extra = put ? 1 : 0;
        std::vector<VARIANT> argv(n + extra), store(n), before(n);
        for (auto& v : argv) VariantInit(&v);
        for (size_t k = 0; k < n; ++k) {
            VARIANT& slot = argv[n + extra - 1 - k];                 // arguments go in reverse order
            VariantInit(&store[k]);
            if (byRef && a.refAt(k)) {
                toVariant(a[k], store[k]); before[k] = store[k];
                slot.vt = VT_BYREF | VT_VARIANT; slot.pvarVal = &store[k];
            } else toVariant(a[k], slot);
        }
        DISPID putId = DISPID_PROPERTYPUT;
        DISPPARAMS dp; ZeroMemory(&dp, sizeof dp);
        if (put) { toVariant(*put, argv[0]); dp.cNamedArgs = 1; dp.rgdispidNamedArgs = &putId; }
        dp.cArgs = (UINT)argv.size(); dp.rgvarg = argv.empty() ? nullptr : argv.data();
        VARIANT res; VariantInit(&res); ZeroMemory(&ei, sizeof ei); UINT argErr = 0;
        HRESULT hr = disp->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, flags, &dp, put ? nullptr : &res, &ei, &argErr);
        std::vector<std::pair<Value*, Value>> back;
        if (SUCCEEDED(hr)) {
            for (size_t k = 0; k < n; ++k)
                if (byRef && a.refAt(k) && std::memcmp(&store[k], &before[k], sizeof(VARIANT)) != 0) back.push_back({a.refAt(k), attach(fromVariant(store[k]))});
            result = attach(fromVariant(res));
        }
        VariantClear(&res);
        for (auto& v : argv) if (!(v.vt & VT_BYREF)) VariantClear(&v);
        for (auto& v : store) VariantClear(&v);
        for (auto& b : back) storeValue(*b.first, b.second);
        return hr;
    }
    Value invoke(DISPID id, WORD flags, Args& a, const Value* put, const std::string& name) {
        ObjectPtr hold = shared_from_this();
        EXCEPINFO ei; Value r;
        bool refs = false; for (size_t k = 0; k < a.size(); ++k) if (a.refAt(k)) refs = true;
        HRESULT hr = call(id, flags, a, put, refs, r, ei);
        if (refs && (hr == DISP_E_TYPEMISMATCH || hr == DISP_E_BADVARTYPE)) hr = call(id, flags, a, put, false, r, ei);    // a server that wants plain values
        if (put && (flags & DISPATCH_PROPERTYPUTREF) && (hr == DISP_E_MEMBERNOTFOUND || hr == DISP_E_BADPARAMCOUNT)) hr = call(id, DISPATCH_PROPERTYPUT, a, put, false, r, ei);
        if (FAILED(hr)) raiseHr(hr, name, &ei);
        return r;
    }
    Value get(Interpreter&, const std::string& name, Args& a) override {
        DISPID id; if (!find(name, id)) errMember(name);
        return invoke(id, DISPATCH_METHOD | DISPATCH_PROPERTYGET, a, nullptr, name);
    }
    void set(Interpreter&, const std::string& name, Args& a, const Value& v, bool isSet) override {
        DISPID id; if (!find(name, id)) errMember(name);
        invoke(id, isSet ? DISPATCH_PROPERTYPUTREF : DISPATCH_PROPERTYPUT, a, &v, name);
    }
    bool tryDefault(Interpreter&, Value& out) override {
        EXCEPINFO ei; Args none;
        HRESULT hr = call(DISPID_VALUE, DISPATCH_PROPERTYGET | DISPATCH_METHOD, none, nullptr, false, out, ei);
        if (hr == DISP_E_MEMBERNOTFOUND || hr == DISP_E_UNKNOWNNAME || hr == DISP_E_BADPARAMCOUNT || hr == DISP_E_PARAMNOTOPTIONAL) return false;
        if (FAILED(hr)) raiseHr(hr, "", &ei);
        return true;
    }
    bool enumerate(Interpreter&, const std::function<bool(const Value&)>& each) override {
        DISPPARAMS dp; ZeroMemory(&dp, sizeof dp); VARIANT res; VariantInit(&res);
        IEnumVARIANT* e = nullptr;
        if (SUCCEEDED(disp->Invoke(DISPID_NEWENUM, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD | DISPATCH_PROPERTYGET, &dp, &res, nullptr, nullptr)) &&
            (res.vt == VT_UNKNOWN || res.vt == VT_DISPATCH) && res.punkVal) res.punkVal->QueryInterface(IID_IEnumVARIANT, (void**)&e);
        VariantClear(&res);
        if (!e) disp->QueryInterface(IID_IEnumVARIANT, (void**)&e);
        if (!e) return false;
        std::unique_ptr<IEnumVARIANT, void (*)(IEnumVARIANT*)> own(e, [](IEnumVARIANT* p) { p->Release(); });
        while (true) {
            VARIANT item; VariantInit(&item); ULONG got = 0;
            HRESULT hr = e->Next(1, &item, &got);
            if (FAILED(hr)) raiseHr(hr, "");                          // a WMI query that went wrong shows only now
            if (hr != S_OK || got != 1) return true;
            Value v = attach(fromVariant(item)); VariantClear(&item);
            if (!each(v)) return true;
        }
    }
};
bool Interpreter::sameObject(const Value& a, const Value& b) {
    if (a.ref == b.ref) return true;
    if (!a.ref || !b.ref || !a.obj()->isComRef() || !b.obj()->isComRef()) return false;
    IUnknown *x = nullptr, *y = nullptr;                              // COM identity: the same IUnknown
    static_cast<ComObject*>(a.obj())->disp->QueryInterface(IID_IUnknown, (void**)&x);
    static_cast<ComObject*>(b.obj())->disp->QueryInterface(IID_IUnknown, (void**)&y);
    bool same = x && x == y;
    if (x) x->Release();
    if (y) y->Release();
    return same;
}
static Value fromDispatch(IDispatch* d) {
    if (!d) return Value::nothing();
    IDispatch* s = nullptr;
    if (SUCCEEDED(d->QueryInterface(IID_AmberShim, (void**)&s)) && s) { Value v = Value::object(static_cast<Shim*>(s)->obj); s->Release(); return v; }   // one of ours, coming back
    return Value::object(std::make_shared<ComObject>(d));
}
// A COM array of any dimensions and element type. Bytes stay packed, so a
// downloaded file does not blow up to an array of variants.
static Value fromSafeArray(SAFEARRAY* sa) {
    UINT dims = SafeArrayGetDim(sa); VARTYPE et = VT_VARIANT;
    SafeArrayGetVartype(sa, &et);
    auto ad = std::make_shared<ArrayData>();
    std::vector<LONG> lb(dims), ix(dims);
    for (UINT k = 0; k < dims; ++k) { LONG u = -1; lb[k] = 0; SafeArrayGetLBound(sa, k + 1, &lb[k]); SafeArrayGetUBound(sa, k + 1, &u); ad->uppers.push_back((int)u); }
    for (LONG b : lb) if (b) { ad->lowers.assign(lb.begin(), lb.end()); break; }
    if (et >= VT_I2 && et <= VT_BOOL) ad->elem = et;
    size_t total = ad->total();
    if (et == VT_UI1 && dims == 1) {
        void* p = nullptr; ad->bytes = true; ad->packed = true;
        if (total && SUCCEEDED(SafeArrayAccessData(sa, &p))) { ad->raw.assign((const char*)p, total); SafeArrayUnaccessData(sa); }
        return Value::array(ad);
    }
    ad->data.resize(total);
    for (size_t f = 0; f < total; ++f) {
        size_t rem = f;                                              // our order: the last index runs fastest
        for (UINT k = dims; k-- > 0; ) { const size_t n = ad->size(k); ix[k] = lb[k] + (LONG)(rem % n); rem /= n; }
        VARIANT v; VariantInit(&v);
        HRESULT hr = et == VT_VARIANT ? SafeArrayGetElement(sa, ix.data(), &v) : SafeArrayGetElement(sa, ix.data(), et == VT_DECIMAL ? (void*)&v.decVal : (void*)&v.llVal);
        if (et != VT_VARIANT) v.vt = et;
        if (SUCCEEDED(hr)) { ad->data[f] = fromVariant(v); VariantClear(&v); }
    }
    return Value::array(ad);
}
static Value fromVariant(const VARIANT& v) {
    if (v.vt & VT_ARRAY) { SAFEARRAY* sa = (v.vt & VT_BYREF) ? (v.pparray ? *v.pparray : nullptr) : v.parray; return sa ? fromSafeArray(sa) : makeArray({}); }
    if (v.vt & VT_BYREF) {
        VARIANT t; VariantInit(&t);
        if (FAILED(VariantCopyInd(&t, const_cast<VARIANT*>(&v)))) return Value::empty();
        Value r = fromVariant(t); VariantClear(&t); return r;
    }
    switch (v.vt) {
        case VT_EMPTY: case VT_VOID: return Value::empty();
        case VT_NULL: return Value::null();
        case VT_BOOL: return Value::boolean(v.boolVal != VARIANT_FALSE);
        case VT_I1:   return Value::int16(v.cVal);
        case VT_UI1:  return Value::byteVal(v.bVal);
        case VT_I2:   return Value::int16(v.iVal);
        case VT_UI2:  return Value::integer(v.uiVal);
        case VT_I4: case VT_INT: case VT_HRESULT: return Value::integer((int32_t)v.lVal);
        case VT_UI4: case VT_UINT: return v.ulVal <= (ULONG)INT32_MAX ? Value::integer((int32_t)v.ulVal) : Value::big((long long)v.ulVal);
        case VT_I8:   return Value::big(v.llVal);
        case VT_UI8:  return v.ullVal <= (ULONGLONG)LLONG_MAX ? Value::big((long long)v.ullVal) : Value::number((double)v.ullVal);
        case VT_R4:   return Value::sng(v.fltVal);
        case VT_R8:   return Value::number(v.dblVal);
        case VT_CY:   return Value::currency(v.cyVal.int64);
        case VT_DATE: return Value::date(v.date);
        case VT_DECIMAL: {
            // A bigint from a database comes in like this too, and may have more digits than a Double holds.
            const DECIMAL& dec = v.decVal; const ULONGLONG n = dec.Lo64;
            if (!dec.scale && !dec.Hi32 && n >> 53 && n <= (ULONGLONG)LLONG_MAX) return Value::big(dec.sign ? -(long long)n : (long long)n);
            double d = 0; VarR8FromDec(const_cast<DECIMAL*>(&dec), &d); return Value::number(d);
        }
        case VT_BSTR: return Value::str(bstrToUtf8(v.bstrVal));
        case VT_DISPATCH: return fromDispatch(v.pdispVal);
        case VT_UNKNOWN: {
            IDispatch* d = nullptr;
            if (!v.punkVal || FAILED(v.punkVal->QueryInterface(IID_IDispatch, (void**)&d)) || !d) return Value::nothing();
            Value r = fromDispatch(d); d->Release(); return r;
        }
        case VT_ERROR: return Value::missing();
        default: raiseErr(458, standardError(458));
    }
}
static void toVariant(const Value& val, VARIANT& out) {
    VariantInit(&out);
    switch (val.type) {
        case Value::Type::Empty:    return;
        case Value::Type::Null:     out.vt = VT_NULL; return;
        case Value::Type::Missing:  out.vt = VT_ERROR; out.scode = DISP_E_PARAMNOTFOUND; return;
        case Value::Type::Bool:     out.vt = VT_BOOL; out.boolVal = val.b ? VARIANT_TRUE : VARIANT_FALSE; return;
        case Value::Type::Int:
            if (val.isub == Value::ISub::Byte) { out.vt = VT_UI1; out.bVal = (BYTE)val.i; }
            else if (val.isub == Value::ISub::Integer) { out.vt = VT_I2; out.iVal = (SHORT)val.i; }
            else { out.vt = VT_I4; out.lVal = val.i; }
            return;
        case Value::Type::Int64:                                      // what VBScript would send, as long as it is exact
            if (val.i64 >= -9007199254740992LL && val.i64 <= 9007199254740992LL) { out.vt = VT_R8; out.dblVal = (double)val.i64; }
            else { out.vt = VT_I8; out.llVal = val.i64; }
            return;
        case Value::Type::Currency: out.vt = VT_CY; out.cyVal.int64 = val.i64; return;
        case Value::Type::Date:     out.vt = VT_DATE; out.date = val.d; return;
        case Value::Type::Double:   if (val.single) { out.vt = VT_R4; out.fltVal = (FLOAT)val.d; } else { out.vt = VT_R8; out.dblVal = val.d; } return;
        case Value::Type::String:   { std::wstring w = utf8ToWide(val.s()); out.vt = VT_BSTR; out.bstrVal = SysAllocStringLen(w.data(), (UINT)w.size()); return; }
        case Value::Type::Object:
            out.vt = VT_DISPATCH; out.pdispVal = nullptr;
            if (!val.ref) return;
            if (val.obj()->isComRef()) { out.pdispVal = static_cast<ComObject*>(val.obj())->disp; out.pdispVal->AddRef(); }
            else out.pdispVal = new Shim(val.objPtr());
            return;
        case Value::Type::Array: break;
    }
    const ArrayData* ad = val.arrRaw();
    UINT dims = (UINT)ad->uppers.size();
    if (ad->bytes && dims == 1) {
        std::string b = ad->byteString();
        SAFEARRAY* sa = SafeArrayCreateVector(VT_UI1, 0, (ULONG)b.size()); void* p = nullptr;
        if (sa && !b.empty() && SUCCEEDED(SafeArrayAccessData(sa, &p))) { std::memcpy(p, b.data(), b.size()); SafeArrayUnaccessData(sa); }
        out.vt = VT_ARRAY | VT_UI1; out.parray = sa;
        return;
    }
    if (!dims) { out.vt = VT_ARRAY | VT_VARIANT; out.parray = SafeArrayCreateVector(VT_VARIANT, 0, 0); return; }
    std::vector<SAFEARRAYBOUND> b(dims);
    for (UINT k = 0; k < dims; ++k) { b[k].lLbound = ad->lower(k); b[k].cElements = (ULONG)ad->size(k); }
    const VARTYPE et = (VARTYPE)ad->elem;                            // an array of texts that came from COM goes back as one
    SAFEARRAY* sa = SafeArrayCreate(et, dims, b.data());
    if (!sa) raiseErr(7, "Out of memory");
    std::vector<LONG> ix(dims);
    for (size_t f = 0; f < ad->data.size(); ++f) {
        size_t rem = f;
        for (UINT k = dims; k-- > 0; ) { const size_t n = ad->size(k); ix[k] = b[k].lLbound + (LONG)(rem % n); rem /= n; }
        VARIANT e; toVariant(ad->data[f], e);
        if (et == VT_VARIANT) SafeArrayPutElement(sa, ix.data(), &e);                      // copies it
        else if (SUCCEEDED(VariantChangeType(&e, &e, 0, et))) SafeArrayPutElement(sa, ix.data(), et == VT_BSTR ? (void*)e.bstrVal : et == VT_DISPATCH ? (void*)e.pdispVal : (void*)&e.llVal);
        VariantClear(&e);
    }
    out.vt = VT_ARRAY | et; out.parray = sa;
}
static CLSID classOf(const std::string& progid) {
    CLSID c; std::wstring w = utf8ToWide(progid);
    HRESULT hr = !progid.empty() && progid[0] == '{' ? CLSIDFromString(w.c_str(), &c) : CLSIDFromProgID(w.c_str(), &c);
    if (FAILED(hr)) raiseErr(429, "ActiveX component can't create object: '" + progid + "'");
    return c;
}
static Value wrapUnknown(IUnknown* u, const std::string& progid) {
    IDispatch* d = nullptr;
    HRESULT hr = u->QueryInterface(IID_IDispatch, (void**)&d);
    u->Release();
    if (FAILED(hr) || !d) raiseErr(430, "Class doesn't support Automation: '" + progid + "'");
    Value v = Value::object(std::make_shared<ComObject>(d));
    d->Release();
    return v;
}
static Value createComObject(const std::string& progid, const std::string& server) {
    if (progid.empty()) errBadCall();
    CLSID c = classOf(progid);
    IUnknown* u = nullptr; HRESULT hr;
    if (server.empty()) hr = CoCreateInstance(c, nullptr, CLSCTX_INPROC_SERVER | CLSCTX_INPROC_HANDLER | CLSCTX_LOCAL_SERVER, IID_IUnknown, (void**)&u);
    else {
        std::wstring w = utf8ToWide(server); COSERVERINFO si; ZeroMemory(&si, sizeof si); si.pwszName = &w[0];
        MULTI_QI q; ZeroMemory(&q, sizeof q); q.pIID = &IID_IUnknown;
        hr = CoCreateInstanceEx(c, nullptr, CLSCTX_REMOTE_SERVER, &si, 1, &q);
        if (SUCCEEDED(hr)) { hr = q.hr; u = q.pItf; }
    }
    if (FAILED(hr) || !u) {
        long n = errorNumber((long)hr);
        raiseErr(n == 70 || n == 462 ? n : 429, (n == 70 || n == 462 ? standardError(n) : std::string("ActiveX component can't create object")) + ": '" + progid + "'");
    }
    return wrapUnknown(u, progid);
}
static Value getComObject(const std::string& path, bool hasPath, const std::string& progid) {
    IUnknown* u = nullptr;
    if (!hasPath) {                                                  // GetObject(, "Excel.Application"): the running one
        if (progid.empty()) errBadCall();
        CLSID c = classOf(progid);
        if (FAILED(GetActiveObject(c, nullptr, &u)) || !u) raiseErr(429, "ActiveX component can't create object: '" + progid + "'");
        return wrapUnknown(u, progid);
    }
    if (path.empty()) return createComObject(progid, std::string());
    std::wstring w = utf8ToWide(path); HRESULT hr;
    if (progid.empty()) {
        IDispatch* d = nullptr;
        BIND_OPTS bo; ZeroMemory(&bo, sizeof bo); bo.cbStruct = sizeof bo; bo.grfMode = STGM_READWRITE;
        hr = CoGetObject(w.c_str(), &bo, IID_IDispatch, (void**)&d);
        if (FAILED(hr) || !d) raiseHr(FAILED(hr) ? hr : E_FAIL, path);
        Value v = Value::object(std::make_shared<ComObject>(d)); d->Release();
        return v;
    }
    CLSID c = classOf(progid);
    hr = CoCreateInstance(c, nullptr, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER, IID_IUnknown, (void**)&u);
    if (FAILED(hr) || !u) raiseErr(429, "ActiveX component can't create object: '" + progid + "'");
    IPersistFile* pf = nullptr;
    if (FAILED(u->QueryInterface(IID_IPersistFile, (void**)&pf)) || !pf) { u->Release(); raiseErr(430, standardError(430)); }
    hr = pf->Load(w.c_str(), STGM_READWRITE); pf->Release();
    if (FAILED(hr)) { u->Release(); raiseHr(hr, path); }
    return wrapUnknown(u, progid);
}
// ------------------------------------------------------------ events
// Amber.CreateObject("ADODB.Recordset", "rs_") and Amber.ConnectObject rs, "rs_":
// when the object raises MoveComplete, the script's rs_MoveComplete is called.
static void writeBack(VARIANT& slot, const Value& v) {               // what a handler did to a ByRef argument
    const VARTYPE t = slot.vt & (VARTYPE)~VT_BYREF; VARIANT now;
    toVariant(v, now);
    if (t == VT_VARIANT) { VariantClear(slot.pvarVal); *slot.pvarVal = now; return; }
    if (t == (VT_ARRAY | VT_VARIANT) && now.vt == t && SUCCEEDED(SafeArrayDestroy(*slot.pparray))) { *slot.pparray = now.parray; return; }
    if (!(t & VT_ARRAY) && SUCCEEDED(VariantChangeType(&now, &now, 0, t))) switch (t) {
        case VT_BOOL: *slot.pboolVal = now.boolVal; break;
        case VT_UI1:  *slot.pbVal = now.bVal; break;
        case VT_I2:   *slot.piVal = now.iVal; break;
        case VT_UI2:  *slot.puiVal = now.uiVal; break;
        case VT_I4: case VT_INT: case VT_UI4: case VT_UINT: *slot.plVal = now.lVal; break;
        case VT_I8: case VT_UI8: *slot.pllVal = now.llVal; break;
        case VT_R4:   *slot.pfltVal = now.fltVal; break;
        case VT_R8:   *slot.pdblVal = now.dblVal; break;
        case VT_CY:   *slot.pcyVal = now.cyVal; break;
        case VT_DATE: *slot.pdate = now.date; break;
        case VT_BSTR: SysFreeString(*slot.pbstrVal); *slot.pbstrVal = now.bstrVal; now.vt = VT_EMPTY; break;
        case VT_DISPATCH: if (*slot.ppdispVal) (*slot.ppdispVal)->Release(); *slot.ppdispVal = now.pdispVal; now.vt = VT_EMPTY; break;
        default: break;
    }
    VariantClear(&now);
}
static void fireEvent(const std::string& name, DISPPARAMS* dp) {
    if (!g_interp || g_interp->quitPending) return;
    Sym* sym = g_interp->symbol(name);
    ProcP f = sym->proc;
    if (!f && sym->v.isObject() && sym->v.ref) if (auto* r = dynamic_cast<FuncRefObject*>(sym->v.obj())) f = r->proc;      // Set rs_MoveComplete = GetRef("Moved")
    const size_t n = dp ? dp->cArgs : 0;
    if (!f || f->params.size() != n) return;                         // the script does not care about this one
    std::vector<Value> vals(n);
    for (size_t k = 0; k < n; ++k) vals[k] = fromVariant(dp->rgvarg[n - 1 - k]);
    const std::vector<Value> before = vals;
    Args a;
    for (Value& v : vals) { a.push_back(v); a.refs.push_back(&v); }
    try { g_interp->callProc(f.get(), a, nullptr); }
    catch (QuitSignal& q) { g_interp->quitPending = true; g_interp->quitCode = q.code; g_interp->quitting = false; return; }
    catch (AmberError&) { return; }                                  // shown already, unless it is to be ignored; the script goes on
    for (size_t k = 0; k < n; ++k) {
        VARIANT& slot = dp->rgvarg[n - 1 - k];
        if ((slot.vt & VT_BYREF) && (vals[k].type != before[k].type || vals[k].ref != before[k].ref || vals[k].i64 != before[k].i64)) writeBack(slot, vals[k]);
    }
}
struct EventSink final : IDispatch {
    LONG refs = 1; IID iid; std::string prefix; std::map<DISPID, std::string> names;
    IConnectionPoint* point = nullptr; DWORD cookie = 0; IUnknown* source = nullptr;       // source: the identity of the object
    virtual ~EventSink() = default;
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID i, void** out) override {
        if (!out) return E_POINTER;
        if (IsEqualIID(i, IID_IUnknown) || IsEqualIID(i, IID_IDispatch) || IsEqualIID(i, iid)) { *out = static_cast<IDispatch*>(this); AddRef(); return S_OK; }
        *out = nullptr; return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return (ULONG)InterlockedIncrement(&refs); }
    ULONG STDMETHODCALLTYPE Release() override { LONG n = InterlockedDecrement(&refs); if (!n) delete this; return (ULONG)n; }
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* n) override { if (n) *n = 0; return S_OK; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo** t) override { if (t) *t = nullptr; return DISP_E_BADINDEX; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override { return DISP_E_UNKNOWNNAME; }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID id, REFIID, LCID, WORD, DISPPARAMS* dp, VARIANT* res, EXCEPINFO*, UINT*) override {
        if (res) VariantInit(res);
        auto it = names.find(id);
        if (it != names.end()) try { fireEvent(prefix + it->second, dp); } catch (...) { return E_FAIL; }
        return S_OK;
    }
    void disconnect() { if (point) { point->Unadvise(cookie); point->Release(); point = nullptr; } if (source) { source->Release(); source = nullptr; } Release(); }
};
static std::vector<EventSink*> g_sinks;
template <class T> struct ComPtr {                                   // lets go by itself
    T* p = nullptr;
    ComPtr() = default;
    ComPtr(const ComPtr&) = delete;
    ComPtr& operator=(const ComPtr&) = delete;
    ~ComPtr() { if (p) p->Release(); }
    T** out() { return &p; }
    T* operator->() const { return p; }
    explicit operator bool() const { return p != nullptr; }
};
// The interface among those of a class that is its default for calls (source false)
// or for events (source true).
static void defaultInterface(ITypeInfo* cls, bool source, ComPtr<ITypeInfo>& out) {
    TYPEATTR* a = nullptr;
    if (FAILED(cls->GetTypeAttr(&a))) return;
    for (UINT i = 0; i < a->cImplTypes && !out; ++i) {
        INT flags = 0; HREFTYPE h;
        if (FAILED(cls->GetImplTypeFlags(i, &flags)) || !(flags & IMPLTYPEFLAG_FDEFAULT) || !!(flags & IMPLTYPEFLAG_FSOURCE) != source) continue;
        if (SUCCEEDED(cls->GetRefTypeOfImplType(i, &h))) cls->GetRefTypeInfo(h, out.out());
    }
    cls->ReleaseTypeAttr(a);
}
static bool typeId(ITypeInfo* t, GUID& id) { TYPEATTR* a = nullptr; if (!t || FAILED(t->GetTypeAttr(&a))) return false; id = a->guid; t->ReleaseTypeAttr(a); return true; }
// The type of an object's class: from the object, or else from its type library.
static void classInfo(IDispatch* d, const CLSID* clsid, ComPtr<ITypeInfo>& cls) {
    ComPtr<IProvideClassInfo> pci; ComPtr<ITypeInfo> own; ComPtr<ITypeLib> lib; UINT at = 0; GUID mine, other;
    if (SUCCEEDED(d->QueryInterface(IID_IProvideClassInfo, (void**)pci.out())) && pci && SUCCEEDED(pci->GetClassInfo(cls.out())) && cls) return;
    if (FAILED(d->GetTypeInfo(0, LOCALE_USER_DEFAULT, own.out())) || !own || FAILED(own->GetContainingTypeLib(lib.out(), &at)) || !lib) return;
    if (clsid && SUCCEEDED(lib->GetTypeInfoOfGuid(*clsid, cls.out())) && cls) return;
    if (!typeId(own.p, mine)) return;
    for (UINT i = 0; i < lib->GetTypeInfoCount() && !cls; ++i) {
        TYPEKIND k; ComPtr<ITypeInfo> c, main;
        if (FAILED(lib->GetTypeInfoType(i, &k)) || k != TKIND_COCLASS || FAILED(lib->GetTypeInfo(i, c.out())) || !c) continue;
        defaultInterface(c.p, false, main);
        if (typeId(main.p, other) && IsEqualGUID(mine, other)) { cls.p = c.p; c.p = nullptr; }
    }
}
static void connectEvents(const Value& v, const std::string& prefix, const std::string& progid) {
    auto fail = [] { throw AmberError((long)(int32_t)0x80020009, "Could not connect object", "Amber"); };
    if (!v.isObject()) errMismatch();
    if (!v.ref) errBadCall();
    if (!v.obj()->isComRef()) fail();
    IDispatch* d = static_cast<ComObject*>(v.obj())->disp;
    CLSID clsid; const bool known = !progid.empty() && SUCCEEDED(CLSIDFromProgID(utf8ToWide(progid).c_str(), &clsid));
    ComPtr<ITypeInfo> cls, src; ComPtr<IConnectionPointContainer> points; ComPtr<IConnectionPoint> point;
    classInfo(d, known ? &clsid : nullptr, cls);
    if (cls) defaultInterface(cls.p, true, src);
    std::unique_ptr<EventSink, void (*)(EventSink*)> sink(new EventSink(), [](EventSink* s) { s->Release(); });
    sink->prefix = prefix;
    if (!src || !typeId(src.p, sink->iid) || FAILED(d->QueryInterface(IID_IConnectionPointContainer, (void**)points.out())) || !points ||
        FAILED(points->FindConnectionPoint(sink->iid, point.out())) || !point) fail();
    TYPEATTR* a = nullptr;
    if (SUCCEEDED(src->GetTypeAttr(&a))) {
        for (UINT i = 0; i < a->cFuncs; ++i) {
            FUNCDESC* f = nullptr; BSTR name = nullptr; UINT n = 0;
            if (FAILED(src->GetFuncDesc(i, &f))) continue;
            if (SUCCEEDED(src->GetNames(f->memid, &name, 1, &n)) && n) sink->names[f->memid] = bstrToUtf8(name);
            SysFreeString(name); src->ReleaseFuncDesc(f);
        }
        src->ReleaseTypeAttr(a);
    }
    if (FAILED(point->Advise(sink.get(), &sink->cookie))) fail();
    sink->point = point.p; point.p = nullptr;
    d->QueryInterface(IID_IUnknown, (void**)&sink->source);
    g_sinks.push_back(sink.release());
}
static void disconnectEvents(const Value* v) {                       // of one object, or of all at the end of the script
    ComPtr<IUnknown> id;
    if (v && !v->isObject()) errMismatch();
    if (v && !v->ref) errBadCall();
    if (v && !v->obj()->isComRef()) return;
    if (v) static_cast<ComObject*>(v->obj())->disp->QueryInterface(IID_IUnknown, (void**)id.out());
    std::vector<EventSink*> keep, go;
    for (EventSink* s : g_sinks) (v && s->source != id.p ? keep : go).push_back(s);
    g_sinks.swap(keep);
    for (EventSink* s : go) s->disconnect();
}
static Value loadPicture(const std::string& p) {
    IDispatch* d = nullptr; VARIANT v; VariantInit(&v);
    std::wstring w = utf8ToWide(path::absolute(p)); v.vt = VT_BSTR; v.bstrVal = SysAllocString(w.c_str());
    HRESULT hr = OleLoadPictureFile(v, &d);
    VariantClear(&v);
    if (FAILED(hr) || !d) raiseErr(isFile(p) ? 481 : 53, standardError(isFile(p) ? 481 : 53) + ": '" + p + "'");
    Value r = Value::object(std::make_shared<ComObject>(d)); d->Release();
    return r;
}
// Office and others refuse calls while they are busy ("Call was rejected by
// callee"). Keep trying for a while instead of failing at once.
struct RetryFilter final : IMessageFilter {
    LONG refs = 1;
    virtual ~RetryFilter() = default;
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** out) override {
        if (IsEqualIID(iid, IID_IUnknown) || IsEqualIID(iid, IID_IMessageFilter)) { *out = this; AddRef(); return S_OK; }
        *out = nullptr; return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return (ULONG)InterlockedIncrement(&refs); }
    ULONG STDMETHODCALLTYPE Release() override { LONG n = InterlockedDecrement(&refs); if (!n) delete this; return (ULONG)n; }
    DWORD STDMETHODCALLTYPE HandleInComingCall(DWORD, HTASK, DWORD, LPINTERFACEINFO) override { return SERVERCALL_ISHANDLED; }
    DWORD STDMETHODCALLTYPE RetryRejectedCall(HTASK, DWORD waited, DWORD why) override { return why == SERVERCALL_RETRYLATER && waited < 30000 ? 150 : (DWORD)-1; }
    DWORD STDMETHODCALLTYPE MessagePending(HTASK, DWORD, DWORD) override { return PENDINGMSG_WAITDEFPROCESS; }
};

// ------------------------------------------------------------ Mouse and Screen
struct MouseObject : IObject {
    static void button(const std::string& btn, bool down) {
        std::string b = btn.empty() ? "left" : toLower(btn);
        DWORD f;
        if      (b == "left")   f = down ? MOUSEEVENTF_LEFTDOWN   : MOUSEEVENTF_LEFTUP;
        else if (b == "right")  f = down ? MOUSEEVENTF_RIGHTDOWN  : MOUSEEVENTF_RIGHTUP;
        else if (b == "middle") f = down ? MOUSEEVENTF_MIDDLEDOWN : MOUSEEVENTF_MIDDLEUP;
        else raiseErr(5, "Mouse: unknown button '" + btn + "' (use left, right or middle)");
        mouse_event(f, 0, 0, 0, 0);
    }
    std::string typeName() const override { return "Mouse"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string m = toLower(name);
        if (m == "move") {
            int x = (int)needInt(in, a, 0, name), y = (int)needInt(in, a, 1, name); long long speed = optInt(in, a, 2, 0);
            POINT p; GetCursorPos(&p);
            int steps = speed <= 0 ? 0 : (int)std::min(speed * 10, 400LL);      // a visible glide
            for (int s = 1; s < steps; ++s) { SetCursorPos(p.x + (x - p.x) * s / steps, p.y + (y - p.y) * s / steps); Sleep(5); }
            SetCursorPos(x, y);
            return Value::empty();
        }
        if (m == "click") {
            std::string b = optStr(in, a, 0, "left");
            if (a.has(1) && a.has(2)) SetCursorPos((int)needInt(in, a, 1, name), (int)needInt(in, a, 2, name));
            for (long long n = std::max(optInt(in, a, 3, 1), 1LL); n > 0; --n) { button(b, true); button(b, false); }
            return Value::empty();
        }
        if (m == "down" || m == "up") { button(optStr(in, a, 0, "left"), m == "down"); return Value::empty(); }
        if (m == "wheel") {
            std::string d = toLower(optStr(in, a, 0, "up"));
            if (d != "up" && d != "down") errBadCall();
            mouse_event(MOUSEEVENTF_WHEEL, 0, 0, (DWORD)(int)(WHEEL_DELTA * optInt(in, a, 1, 1) * (d == "down" ? -1 : 1)), 0);
            return Value::empty();
        }
        if (m == "x" || m == "y" || m == "getpos") {
            POINT p; GetCursorPos(&p);
            if (m != "getpos") return Value::integer((int32_t)(m == "x" ? p.x : p.y));
            return makeArray({Value::integer((int32_t)p.x), Value::integer((int32_t)p.y)});
        }
        errMember(name);
    }
};
struct ScreenObject : IObject {
    std::string typeName() const override { return "Screen"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string m = toLower(name);
        if (m == "pixelcolor" || m == "getpixel") {
            int x = (int)needInt(in, a, 0, name), y = (int)needInt(in, a, 1, name);
            HDC dc = GetDC(nullptr); COLORREF c = GetPixel(dc, x, y); ReleaseDC(nullptr, dc);
            if (c == CLR_INVALID) raiseErr(5, "Screen.PixelColor: coordinates off-screen");
            return Value::integer((int32_t)((GetRValue(c) << 16) | (GetGValue(c) << 8) | GetBValue(c)));       // 0xRRGGBB
        }
        if (m == "width")  return Value::integer(GetSystemMetrics(SM_CXSCREEN));
        if (m == "height") return Value::integer(GetSystemMetrics(SM_CYSCREEN));
        errMember(name);
    }
};
static ObjectPtr makeMouseObj()  { return std::make_shared<MouseObject>(); }
static ObjectPtr makeScreenObj() { return std::make_shared<ScreenObject>(); }

// ------------------------------------------------------------ Sound
static bool soundPlay(const std::string& file, bool wait) { return PlaySoundW(utf8ToWide(file).c_str(), nullptr, SND_FILENAME | SND_NODEFAULT | (wait ? SND_SYNC : SND_ASYNC)) != 0; }
static void soundStop() { PlaySoundW(nullptr, nullptr, 0); }
static void soundBeep(int freq, int dur) { Beep((DWORD)std::max(freq, 37), (DWORD)std::max(dur, 0)); }

// ------------------------------------------------------------ Keyboard
// The SendKeys mini-language: literal text, {NAMED} keys with an optional repeat
// ({LEFT 5}), + ^ % for Shift, Ctrl and Alt applied to the next key or a (group),
// ~ for Enter, and {+} {^} {%} {~} {(} {)} {{} {}} for the symbols themselves.
struct KeyboardObject : IObject {
    std::string typeName() const override { return "Keyboard"; }
    static int namedVk(const std::string& name) {
        static const struct { const char* n; int vk; } t[] = {
            {"enter",VK_RETURN},{"return",VK_RETURN},{"tab",VK_TAB},{"esc",VK_ESCAPE},{"escape",VK_ESCAPE},{"space",VK_SPACE},
            {"backspace",VK_BACK},{"bs",VK_BACK},{"bksp",VK_BACK},{"delete",VK_DELETE},{"del",VK_DELETE},{"insert",VK_INSERT},{"ins",VK_INSERT},
            {"home",VK_HOME},{"end",VK_END},{"pgup",VK_PRIOR},{"pageup",VK_PRIOR},{"pgdn",VK_NEXT},{"pagedown",VK_NEXT},{"up",VK_UP},{"down",VK_DOWN},
            {"left",VK_LEFT},{"right",VK_RIGHT},{"capslock",VK_CAPITAL},{"numlock",VK_NUMLOCK},{"scrolllock",VK_SCROLL},{"prtsc",VK_SNAPSHOT},
            {"printscreen",VK_SNAPSHOT},{"break",VK_CANCEL},{"pause",VK_PAUSE},{"clear",VK_CLEAR},{"help",VK_HELP},{"shift",VK_SHIFT},{"ctrl",VK_CONTROL},
            {"control",VK_CONTROL},{"alt",VK_MENU},{"menu",VK_MENU},{"win",VK_LWIN},{"lwin",VK_LWIN},{"rwin",VK_RWIN},{"apps",VK_APPS}};
        std::string n = toLower(name);
        for (auto& k : t) if (n == k.n) return k.vk;
        if (n.size() >= 2 && n.size() <= 3 && n[0] == 'f' && isDigitC(n[1]) && (n.size() == 2 || isDigitC(n[2]))) { int f = std::atoi(n.c_str() + 1); if (f >= 1 && f <= 24) return VK_F1 + f - 1; }
        return -1;
    }
    static void key(int vk, bool down) {
        INPUT i; ZeroMemory(&i, sizeof i); i.type = INPUT_KEYBOARD;
        i.ki.wVk = (WORD)vk; i.ki.wScan = (WORD)MapVirtualKeyW((UINT)vk, MAPVK_VK_TO_VSC); i.ki.dwFlags = down ? 0 : KEYEVENTF_KEYUP;
        switch (vk) {                                                // without this flag these are the numeric keypad's keys
            case VK_UP: case VK_DOWN: case VK_LEFT: case VK_RIGHT: case VK_HOME: case VK_END: case VK_PRIOR: case VK_NEXT: case VK_INSERT:
            case VK_DELETE: case VK_SNAPSHOT: case VK_NUMLOCK: case VK_LWIN: case VK_RWIN: case VK_APPS: case VK_CANCEL: i.ki.dwFlags |= KEYEVENTF_EXTENDEDKEY; break;
            default: break;
        }
        SendInput(1, &i, sizeof i);
    }
    static void tap(int vk, bool shift) { if (shift) key(VK_SHIFT, true); key(vk, true); key(vk, false); if (shift) key(VK_SHIFT, false); }
    // One character. Those that need AltGr or are not on the keyboard at all (@ and
    // the euro sign on many layouts) are sent as the character itself.
    static void type(wchar_t c, bool withModifier) {
        if (c == L'\n') return;                                      // CR LF is one Enter
        if (c == L'\r') { tap(VK_RETURN, false); return; }
        SHORT s = VkKeyScanW(c); int mods = s == -1 ? 0 : (s >> 8) & 0xFF;
        bool letterCaps = (GetKeyState(VK_CAPITAL) & 1) && ((c >= L'a' && c <= L'z') || (c >= L'A' && c <= L'Z'));
        if (s != -1 && (withModifier || (!(mods & 6) && !letterCaps))) { tap(s & 0xFF, (mods & 1) && !withModifier); return; }
        INPUT i[2]; ZeroMemory(i, sizeof i);
        for (int k = 0; k < 2; ++k) { i[k].type = INPUT_KEYBOARD; i[k].ki.wScan = c; i[k].ki.dwFlags = KEYEVENTF_UNICODE | (k ? KEYEVENTF_KEYUP : 0); }
        SendInput(2, i, sizeof(INPUT));
    }
    static void token(const std::wstring& s, size_t& i, bool mod) {
        if (s[i] == L'~') { tap(VK_RETURN, false); ++i; return; }
        if (s[i] != L'{') { type(s[i++], mod); return; }
        size_t e = s.find(L'}', i + 2);                              // from i + 2, so {}} is a brace
        if (e == std::wstring::npos) errBadCall();
        std::wstring in = s.substr(i + 1, e - i - 1); i = e + 1;
        long repeat = 1; size_t sp = in.rfind(L' ');
        if (sp != std::wstring::npos && sp > 0 && sp + 1 < in.size() && in.find_first_not_of(L"0123456789", sp + 1) == std::wstring::npos) { repeat = std::min(_wtol(in.c_str() + sp + 1), 10000L); in.resize(sp); }
        int vk = in.size() == 1 ? -1 : namedVk(wideToUtf8(in.data(), in.size()));
        if (vk < 0 && in.size() != 1) raiseErr(5, "SendKeys: unknown key '{" + wideToUtf8(in.data(), in.size()) + "}'");
        for (long r = 0; r < repeat; ++r) { if (vk >= 0) tap(vk, false); else type(in[0], mod); }
    }
    static void send(const std::string& spec) {
        std::wstring s = utf8ToWide(spec); size_t i = 0;
        while (i < s.size()) {
            bool sh = false, ct = false, al = false;
            for (; i < s.size(); ++i) { if (s[i] == L'+') sh = true; else if (s[i] == L'^') ct = true; else if (s[i] == L'%') al = true; else break; }
            if (i >= s.size()) break;
            if (sh) key(VK_SHIFT, true);
            if (ct) key(VK_CONTROL, true);
            if (al) key(VK_MENU, true);
            struct Up { bool s, c, a; ~Up() { if (a) key(VK_MENU, false); if (c) key(VK_CONTROL, false); if (s) key(VK_SHIFT, false); } } up{sh, ct, al};
            bool mod = sh || ct || al;
            if (s[i] == L'(') { for (++i; i < s.size() && s[i] != L')'; ) token(s, i, mod); ++i; }
            else token(s, i, mod);
        }
        Sleep(1);
    }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string m = toLower(name);
        if (m == "send" || m == "sendkeys" || m == "type") {
            std::string s = needStr(in, a, 0, name);
            if (m == "type" || optBool(in, a, 1, false)) { for (wchar_t c : utf8ToWide(s)) type(c, false); } else send(s);
            return Value::empty();
        }
        if (m == "down" || m == "up") {
            std::string k = needStr(in, a, 0, name); int vk = namedVk(k);
            std::wstring w = utf8ToWide(k);
            if (vk < 0 && w.size() == 1) { SHORT s = VkKeyScanW(w[0]); if (s != -1) vk = s & 0xFF; }
            if (vk < 0) raiseErr(5, "Keyboard: unknown key '" + k + "'");
            key(vk, m == "down");
            return Value::empty();
        }
        errMember(name);
    }
};
static ObjectPtr makeKeyboardObj() { return std::make_shared<KeyboardObject>(); }
static void sendKeys(const std::string& keys) { KeyboardObject::send(keys); }

// ------------------------------------------------------------ Clipboard
struct ClipboardLock {                                               // another program may hold it for a moment
    bool ok = false;
    ClipboardLock() { for (int k = 0; k < 50 && !ok; ++k) { ok = OpenClipboard(nullptr) != 0; if (!ok) Sleep(10); } }
    ~ClipboardLock() { if (ok) CloseClipboard(); }
};
static bool clipboardSet(const std::string& text) {
    ClipboardLock lock; if (!lock.ok) return false;
    std::wstring w = utf8ToWide(text);
    HGLOBAL h = GlobalAlloc(GMEM_MOVEABLE, (w.size() + 1) * sizeof(wchar_t)); if (!h) return false;
    void* p = GlobalLock(h); if (!p) { GlobalFree(h); return false; }
    std::memcpy(p, w.c_str(), (w.size() + 1) * sizeof(wchar_t)); GlobalUnlock(h);
    EmptyClipboard();
    if (!SetClipboardData(CF_UNICODETEXT, h)) { GlobalFree(h); return false; }          // on success the clipboard owns it
    return true;
}
static std::string clipboardGet() {
    ClipboardLock lock; std::string out;
    HANDLE h = lock.ok ? GetClipboardData(CF_UNICODETEXT) : nullptr;
    const wchar_t* w = h ? (const wchar_t*)GlobalLock(h) : nullptr;
    if (w) { size_t n = 0, most = GlobalSize(h) / sizeof(wchar_t); while (n < most && w[n]) ++n; out = wideToUtf8(w, n); GlobalUnlock(h); }
    return out;
}
struct ClipboardObject : IObject {
    std::string typeName() const override { return "Clipboard"; }
    Value get(Interpreter& in, const std::string& name, Args& a) override {
        std::string m = toLower(name);
        if (m == "set" || m == "settext" || m == "puttext") return Value::boolean(clipboardSet(a.has(0) ? plainText(in, a[0]) : ""));
        if (m == "get" || m == "gettext") return Value::str(clipboardGet());
        if (m == "clear") { ClipboardLock lock; if (lock.ok) EmptyClipboard(); return Value::empty(); }
        errMember(name);
    }
};
static ObjectPtr makeClipboardObj() { return std::make_shared<ClipboardObject>(); }

// ---- TextWindow (Windows) ---------------------------------------------------
// Output pane on top, editable input pane below, Submit bottom-right. The window
// lives on its own thread with its own message loop, so it stays responsive while
// the script is busy and output appears as it is written. The script thread never
// touches a control directly: everything goes through SendMessage/PostMessage, and
// the shared buffers are guarded by a critical section.
#define TWM_FLUSH    (WM_APP + 1)
#define TWM_CLEAR    (WM_APP + 2)
#define TWM_SETOUT   (WM_APP + 3)
#define TWM_SETIN    (WM_APP + 4)
#define TWM_TITLE    (WM_APP + 5)
#define TWM_FONT     (WM_APP + 6)
#define TWM_LAYOUT   (WM_APP + 7)
#define TWM_WRAP     (WM_APP + 8)
#define TWM_SHOW     (WM_APP + 9)
#define TWM_SIZE     (WM_APP + 10)
#define TWM_ACTIVATE (WM_APP + 11)
#define TWM_GETOUT   (WM_APP + 12)
#define TWM_GETIN    (WM_APP + 13)
#define TWM_QUIT     (WM_APP + 14)
#define TW_IDC_OUT    1001
#define TW_IDC_IN     1002
#define TW_IDC_SUBMIT 1003
#define TW_MARGIN     6
#define TW_BTNSTRIP  34
#define TW_BTNW      96
#define TW_BTNH      24

struct TwWin {
    HWND hwnd = nullptr, hOut = nullptr, hIn = nullptr, hBtn = nullptr;
    HFONT font = nullptr;
    HANDLE thread = nullptr, hReady = nullptr, hInput = nullptr, hClosed = nullptr;
    CRITICAL_SECTION cs;
    std::wstring pend;          // written but not yet in the control
    std::wstring kept;          // the transcript while no window exists
    std::wstring inQueue;       // submitted, not yet read
    std::wstring title = L"Amber", fontName = L"Consolas";
    int  wndW = 720, wndH = 460, fontSize = 10;
    bool wordWrap = true, showInput = true, echoInput = true;
    bool submitOnEnter = false, wantVisible = true, eatEnter = false;
};

static WNDPROC g_twPrevEdit = nullptr;
static LONG    g_twClsReg = 0;
static const wchar_t* TW_CLASS = L"AmberTextWindow";

// Lone LF or CR become CRLF, so a script using aLf does not print boxes.
static void twAppendNorm(std::wstring& dst, const std::wstring& s) {
    dst.reserve(dst.size() + s.size());
    for (size_t i = 0; i < s.size(); ++i) {
        wchar_t c = s[i];
        if (c == L'\r') {
            dst += L"\r\n";
            if (i + 1 < s.size() && s[i + 1] == L'\n') ++i;
        } else if (c == L'\n') {
            dst += L"\r\n";
        } else {
            dst += c;
        }
    }
}

static void twLayout(TwWin* self) {
    RECT rc; GetClientRect(self->hwnd, &rc);
    int w = rc.right, h = rc.bottom;
    int cw = w - TW_MARGIN * 2; if (cw < 0) cw = 0;

    if (!self->showInput) {
        int oh = h - TW_MARGIN * 2; if (oh < 0) oh = 0;
        if (IsWindowVisible(self->hIn))  ShowWindow(self->hIn,  SW_HIDE);
        if (IsWindowVisible(self->hBtn)) ShowWindow(self->hBtn, SW_HIDE);
        SetWindowPos(self->hOut, nullptr, TW_MARGIN, TW_MARGIN, cw, oh,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        return;
    }
    // Split what is left after the margins and the button strip, so the panes can
    // never overlap or spill past the bottom however fast the drag.
    int avail = h - TW_MARGIN * 3 - TW_BTNSTRIP; if (avail < 0) avail = 0;
    int inH = 110; if (inH > avail / 2) inH = avail / 2;
    int outH = avail - inH;
    int btnX = w - TW_MARGIN - TW_BTNW; if (btnX < TW_MARGIN) btnX = TW_MARGIN;
    int btnY = TW_MARGIN * 2 + outH + inH + (TW_BTNSTRIP - TW_BTNH) / 2;

    HDWP dwp = BeginDeferWindowPos(3);
    if (dwp) {
        dwp = DeferWindowPos(dwp, self->hOut, nullptr, TW_MARGIN, TW_MARGIN, cw, outH,
                             SWP_NOZORDER | SWP_NOACTIVATE);
        if (dwp) dwp = DeferWindowPos(dwp, self->hIn, nullptr, TW_MARGIN,
                                      TW_MARGIN * 2 + outH, cw, inH,
                                      SWP_NOZORDER | SWP_NOACTIVATE);
        if (dwp) dwp = DeferWindowPos(dwp, self->hBtn, nullptr, btnX, btnY,
                                      TW_BTNW, TW_BTNH,
                                      SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOCOPYBITS);
        if (dwp) EndDeferWindowPos(dwp);
    }
    if (!IsWindowVisible(self->hIn))  ShowWindow(self->hIn,  SW_SHOW);
    if (!IsWindowVisible(self->hBtn)) ShowWindow(self->hBtn, SW_SHOW);
}

static void twApplyFont(TwWin* self) {
    LOGFONTW lf; ZeroMemory(&lf, sizeof(lf));
    HDC hdc = GetDC(nullptr);
    lf.lfHeight = -MulDiv(self->fontSize, GetDeviceCaps(hdc, LOGPIXELSY), 72);
    ReleaseDC(nullptr, hdc);
    lf.lfWeight = FW_NORMAL;
    lf.lfCharSet = DEFAULT_CHARSET;
    lf.lfQuality = CLEARTYPE_QUALITY;
    lf.lfPitchAndFamily = FIXED_PITCH | FF_MODERN;
    lstrcpynW(lf.lfFaceName, self->fontName.c_str(), 32);
    HFONT old = self->font;
    self->font = CreateFontIndirectW(&lf);
    if (!self->font) { self->font = old; return; }
    SendMessageW(self->hOut, WM_SETFONT, (WPARAM)self->font, TRUE);
    SendMessageW(self->hIn,  WM_SETFONT, (WPARAM)self->font, TRUE);
    if (old) DeleteObject(old);
}

static void twFlush(TwWin* self) {
    std::wstring text;
    EnterCriticalSection(&self->cs);
    text.swap(self->pend);
    LeaveCriticalSection(&self->cs);
    if (text.empty()) return;
    int end = GetWindowTextLengthW(self->hOut);
    SendMessageW(self->hOut, EM_SETSEL, (WPARAM)end, (LPARAM)end);
    SendMessageW(self->hOut, EM_REPLACESEL, FALSE, (LPARAM)text.c_str());
    SendMessageW(self->hOut, EM_SCROLLCARET, 0, 0);
}

static void twSubmit(TwWin* self) {
    int n = GetWindowTextLengthW(self->hIn);
    std::wstring buf((size_t)n + 1, L'\0');
    if (n > 0) GetWindowTextW(self->hIn, &buf[0], n + 1);
    buf.resize((size_t)n);

    EnterCriticalSection(&self->cs);
    twAppendNorm(self->inQueue, buf);
    self->inQueue += L"\r\n";                 // a submission always ends a line
    if (self->echoInput) twAppendNorm(self->pend, buf + L"\r\n");
    LeaveCriticalSection(&self->cs);

    if (self->echoInput) twFlush(self);
    SetWindowTextW(self->hIn, L"");
    SetEvent(self->hInput);
}

// Subclass the input pane so Enter / Ctrl+Enter can submit.
static LRESULT CALLBACK twInputProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    TwWin* self = (TwWin*)GetWindowLongPtrW(GetParent(h), GWLP_USERDATA);
    if (m == WM_KEYDOWN && w == VK_RETURN && self) {
        bool ctrl  = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
        bool shift = (GetKeyState(VK_SHIFT)   & 0x8000) != 0;
        if (ctrl || (self->submitOnEnter && !shift)) { twSubmit(self); self->eatEnter = !ctrl; return 0; }
    }
    // The same key press still arrives as a character: without this the emptied
    // pane would start with a blank line, which the next submission returns.
    if (m == WM_CHAR && w == L'\r' && self && self->eatEnter) { self->eatEnter = false; return 0; }
    if (m == WM_CHAR && w == L'\n') return 0;      // swallow the Ctrl+Enter beep
    if (m == WM_CHAR && w == 1) { SendMessageW(h, EM_SETSEL, 0, -1); return 0; }      // Ctrl+A
    return CallWindowProcW(g_twPrevEdit, h, m, w, l);
}

static LRESULT CALLBACK twWndProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    TwWin* self = (TwWin*)GetWindowLongPtrW(h, GWLP_USERDATA);
    switch (m) {
    case WM_NCCREATE:
        self = (TwWin*)((CREATESTRUCTW*)l)->lpCreateParams;
        SetWindowLongPtrW(h, GWLP_USERDATA, (LONG_PTR)self);
        return DefWindowProcW(h, m, w, l);
    case WM_SIZE:           if (self) twLayout(self); return 0;
    case WM_GETMINMAXINFO: {
        MINMAXINFO* mmi = (MINMAXINFO*)l;
        mmi->ptMinTrackSize.x = 360; mmi->ptMinTrackSize.y = 260; return 0; }
    case WM_SETFOCUS:       if (self && self->showInput) SetFocus(self->hIn); return 0;
    case WM_COMMAND:
        if (self && LOWORD(w) == TW_IDC_SUBMIT && HIWORD(w) == BN_CLICKED) {
            twSubmit(self);
            if (self->showInput) SetFocus(self->hIn);
            return 0;
        }
        break;
    case TWM_FLUSH:    if (self) twFlush(self); return 0;
    case TWM_CLEAR:    if (self) SetWindowTextW(self->hOut, L""); return 0;
    case TWM_SETOUT:   if (self) SetWindowTextW(self->hOut, (const wchar_t*)w); return 0;
    case TWM_SETIN:    if (self) SetWindowTextW(self->hIn,  (const wchar_t*)w); return 0;
    case TWM_TITLE:    SetWindowTextW(h, (const wchar_t*)w); return 0;
    case TWM_FONT:     if (self) twApplyFont(self); return 0;
    case TWM_LAYOUT:   if (self) twLayout(self); return 0;
    case TWM_ACTIVATE: ShowWindow(h, SW_SHOW); SetForegroundWindow(h); BringWindowToTop(h); return 0;
    case TWM_SHOW:
        ShowWindow(h, (int)w);
        if ((int)w != SW_HIDE) { SetForegroundWindow(h); if (self && self->showInput) SetFocus(self->hIn); }
        return 0;
    case TWM_SIZE: {
        RECT rc = {0, 0, (LONG)w, (LONG)l};
        AdjustWindowRectEx(&rc, (DWORD)GetWindowLongW(h, GWL_STYLE), FALSE,
                           (DWORD)GetWindowLongW(h, GWL_EXSTYLE));
        SetWindowPos(h, nullptr, 0, 0, rc.right - rc.left, rc.bottom - rc.top,
                     SWP_NOMOVE | SWP_NOZORDER);
        return 0; }
    case TWM_GETOUT: case TWM_GETIN: {
        if (!self) return 0;
        HWND c = (m == TWM_GETOUT) ? self->hOut : self->hIn;
        std::wstring* out = (std::wstring*)l;
        int n = GetWindowTextLengthW(c);
        out->assign((size_t)n + 1, L'\0');
        if (n > 0) GetWindowTextW(c, &(*out)[0], n + 1);
        out->resize((size_t)n);
        return 0; }
    case TWM_WRAP: {                          // wrap is fixed at creation: rebuild
        if (!self) return 0;
        std::wstring keep;
        int n = GetWindowTextLengthW(self->hOut);
        keep.assign((size_t)n + 1, L'\0');
        if (n > 0) GetWindowTextW(self->hOut, &keep[0], n + 1);
        keep.resize((size_t)n);
        DWORD style = WS_CHILD | WS_VISIBLE | WS_VSCROLL | WS_TABSTOP | WS_CLIPSIBLINGS |
                      ES_MULTILINE | ES_AUTOVSCROLL | ES_READONLY | ES_NOHIDESEL;
        if (!self->wordWrap) style |= ES_AUTOHSCROLL | WS_HSCROLL;
        DestroyWindow(self->hOut);
        self->hOut = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", nullptr, style,
                                     0, 0, 10, 10, h, (HMENU)(UINT_PTR)TW_IDC_OUT,
                                     GetModuleHandleW(nullptr), nullptr);
        SendMessageW(self->hOut, EM_SETLIMITTEXT, 0, 0);
        if (self->font) SendMessageW(self->hOut, WM_SETFONT, (WPARAM)self->font, TRUE);
        SetWindowTextW(self->hOut, keep.c_str());
        twLayout(self);
        return 0; }
    case TWM_QUIT:  DestroyWindow(h); return 0;
    case WM_CLOSE:  DestroyWindow(h); return 0;
    case WM_DESTROY:
        if (self) {
            // Keep the transcript: a script almost always reads Text after
            // WaitForClose, and the control is about to disappear.
            int n = GetWindowTextLengthW(self->hOut);
            std::wstring t((size_t)n + 1, L'\0');
            if (n > 0) GetWindowTextW(self->hOut, &t[0], n + 1);
            t.resize((size_t)n);
            EnterCriticalSection(&self->cs);
            t += self->pend; self->pend.clear();        // written but never shown
            self->kept.swap(t);
            self->hwnd = nullptr;   // before signalling, so a WaitForClose that
            LeaveCriticalSection(&self->cs);   // returns at once reads the kept text
            SetEvent(self->hClosed);
            SetEvent(self->hInput);
        }
        PostQuitMessage(0);
        return 0;
    default: break;
    }
    return DefWindowProcW(h, m, w, l);
}

static DWORD WINAPI twUiThread(LPVOID param) {
    TwWin* self = (TwWin*)param;
    if (InterlockedCompareExchange(&g_twClsReg, 1, 0) == 0) {
        WNDCLASSEXW wc; ZeroMemory(&wc, sizeof(wc));
        wc.cbSize = sizeof(wc);
        wc.style = CS_HREDRAW | CS_VREDRAW;
        wc.lpfnWndProc = twWndProc;
        wc.hInstance = GetModuleHandleW(nullptr);
        wc.hCursor = LoadCursorW(nullptr, (LPCWSTR)IDC_ARROW);
        wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
        wc.lpszClassName = TW_CLASS;
        wc.hIcon = LoadIconW(GetModuleHandleW(nullptr), MAKEINTRESOURCEW(1));
        if (!wc.hIcon) wc.hIcon = LoadIconW(nullptr, (LPCWSTR)IDI_APPLICATION);
        if (!RegisterClassExW(&wc)) InterlockedExchange(&g_twClsReg, 0);
    }
    self->hwnd = CreateWindowExW(0, TW_CLASS, self->title.c_str(),
                                 WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
                                 CW_USEDEFAULT, CW_USEDEFAULT, self->wndW, self->wndH,
                                 nullptr, nullptr, GetModuleHandleW(nullptr), self);
    if (!self->hwnd) { SetEvent(self->hReady); return 1; }

    DWORD style = WS_CHILD | WS_VISIBLE | WS_VSCROLL | WS_TABSTOP | WS_CLIPSIBLINGS |
                  ES_MULTILINE | ES_AUTOVSCROLL | ES_READONLY | ES_NOHIDESEL;
    if (!self->wordWrap) style |= ES_AUTOHSCROLL | WS_HSCROLL;
    HINSTANCE hi = GetModuleHandleW(nullptr);
    self->hOut = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", nullptr, style,
                                 0, 0, 10, 10, self->hwnd, (HMENU)(UINT_PTR)TW_IDC_OUT, hi, nullptr);
    self->hIn  = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", nullptr,
                                 WS_CHILD | WS_VISIBLE | WS_VSCROLL | WS_TABSTOP |
                                 WS_CLIPSIBLINGS | ES_MULTILINE | ES_AUTOVSCROLL | ES_WANTRETURN,
                                 0, 0, 10, 10, self->hwnd, (HMENU)(UINT_PTR)TW_IDC_IN, hi, nullptr);
    self->hBtn = CreateWindowExW(0, L"BUTTON", L"Submit",
                                 WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_CLIPSIBLINGS | BS_PUSHBUTTON,
                                 0, 0, TW_BTNW, TW_BTNH, self->hwnd,
                                 (HMENU)(UINT_PTR)TW_IDC_SUBMIT, hi, nullptr);
    SendMessageW(self->hOut, EM_SETLIMITTEXT, 0, 0);
    SendMessageW(self->hIn,  EM_SETLIMITTEXT, 0, 0);
    if (!g_twPrevEdit)
        g_twPrevEdit = (WNDPROC)(LONG_PTR)GetWindowLongPtrW(self->hIn, GWLP_WNDPROC);
    SetWindowLongPtrW(self->hIn, GWLP_WNDPROC, (LONG_PTR)twInputProc);

    twApplyFont(self);
    {   // Restore the transcript when the window is being brought back by Show.
        std::wstring seed;
        EnterCriticalSection(&self->cs);
        seed.swap(self->kept);
        LeaveCriticalSection(&self->cs);
        if (!seed.empty()) SetWindowTextW(self->hOut, seed.c_str());
    }
    twLayout(self);
    if (self->wantVisible) {
        ShowWindow(self->hwnd, SW_SHOW);
        if (self->showInput) SetFocus(self->hIn);
    }
    SetEvent(self->hReady);

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0) > 0) { TranslateMessage(&msg); DispatchMessageW(&msg); }
    self->hwnd = nullptr;                 // never message a destroyed window
    if (self->font) { DeleteObject(self->font); self->font = nullptr; }
    SetEvent(self->hClosed);
    SetEvent(self->hInput);
    return 0;
}

// Wait on an event while still pumping this thread's messages, so the script host's
// apartment is never starved during a blocking read.
static bool twWaitPumped(TwWin* s, HANDLE ev) {
    for (;;) {
        HANDLE hs[2] = { ev, s->hClosed };
        DWORD r = MsgWaitForMultipleObjects(2, hs, FALSE, INFINITE, QS_ALLINPUT);
        if (r == WAIT_OBJECT_0)     return true;
        if (r == WAIT_OBJECT_0 + 1) return false;
        MSG m;
        while (PeekMessageW(&m, nullptr, 0, 0, PM_REMOVE)) { TranslateMessage(&m); DispatchMessageW(&m); }
    }
}

// ---- the API the script object calls ----------------------------------------
static bool twStart(TwWin* s) {
    if (s->thread) { WaitForSingleObject(s->thread, 5000); CloseHandle(s->thread); s->thread = nullptr; }
    ResetEvent(s->hReady);
    ResetEvent(s->hClosed);
    s->thread = CreateThread(nullptr, 0, twUiThread, s, 0, nullptr);
    if (!s->thread) return false;
    WaitForSingleObject(s->hReady, 10000);
    return s->hwnd != nullptr;
}
static void* twOpen(const TwOpts& o) {
    TwWin* s = new TwWin();
    s->title = utf8ToWide(o.title); s->fontName = utf8ToWide(o.fontName);
    s->wndW = o.width; s->wndH = o.height; s->fontSize = o.fontSize;
    s->wordWrap = o.wordWrap; s->showInput = o.showInput; s->echoInput = o.echoInput;
    s->submitOnEnter = o.submitOnEnter; s->wantVisible = o.visible;
    InitializeCriticalSection(&s->cs);
    s->hReady  = CreateEventW(nullptr, TRUE,  FALSE, nullptr);
    s->hInput  = CreateEventW(nullptr, FALSE, FALSE, nullptr);
    s->hClosed = CreateEventW(nullptr, TRUE,  FALSE, nullptr);
    if (!twStart(s)) { DeleteCriticalSection(&s->cs); delete s; return nullptr; }
    return s;
}
static void twWrite(void* h, const std::string& t) {
    TwWin* s = (TwWin*)h; if (!s) return;
    EnterCriticalSection(&s->cs);
    // With no window the text still accumulates, so the transcript stays whole
    // and Show can bring it back.
    twAppendNorm(s->hwnd ? s->pend : s->kept, utf8ToWide(t));
    LeaveCriticalSection(&s->cs);
    if (s->hwnd) SendMessageW(s->hwnd, TWM_FLUSH, 0, 0);
}
static std::string twGetText(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return std::string();
    if (!s->hwnd) {                       // closed: hand back what was kept
        EnterCriticalSection(&s->cs);
        std::wstring t = s->kept;
        LeaveCriticalSection(&s->cs);
        return wideToUtf8(t.c_str(), (int)t.size());
    }
    SendMessageW(s->hwnd, TWM_FLUSH, 0, 0);
    std::wstring out; SendMessageW(s->hwnd, TWM_GETOUT, 0, (LPARAM)&out);
    return wideToUtf8(out.c_str(), (int)out.size());
}
static void twSetText(void* h, const std::string& t) {
    TwWin* s = (TwWin*)h; if (!s) return;
    std::wstring w; twAppendNorm(w, utf8ToWide(t));
    EnterCriticalSection(&s->cs);
    s->pend.clear();
    if (!s->hwnd) s->kept = w;
    LeaveCriticalSection(&s->cs);
    if (s->hwnd) SendMessageW(s->hwnd, TWM_SETOUT, (WPARAM)w.c_str(), 0);
}
static void twClear(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return;
    EnterCriticalSection(&s->cs); s->pend.clear(); s->kept.clear(); LeaveCriticalSection(&s->cs);
    if (s->hwnd) SendMessageW(s->hwnd, TWM_CLEAR, 0, 0);
}
static std::string twGetInput(void* h) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return std::string();
    std::wstring out; SendMessageW(s->hwnd, TWM_GETIN, 0, (LPARAM)&out);
    return wideToUtf8(out.c_str(), (int)out.size());
}
static void twSetInput(void* h, const std::string& t) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return;
    std::wstring w = utf8ToWide(t);
    SendMessageW(s->hwnd, TWM_SETIN, (WPARAM)w.c_str(), 0);
}
static void twClearInput(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return;
    EnterCriticalSection(&s->cs); s->inQueue.clear(); LeaveCriticalSection(&s->cs);
    if (s->hwnd) SendMessageW(s->hwnd, TWM_SETIN, (WPARAM)L"", 0);
}
static bool twHasInput(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return false;
    EnterCriticalSection(&s->cs); bool any = !s->inQueue.empty(); LeaveCriticalSection(&s->cs);
    return any;
}
// Returns false when the window closed with nothing left to hand back.
static bool twReadLine(void* h, std::string& out) {
    TwWin* s = (TwWin*)h; if (!s) return false;
    for (;;) {
        EnterCriticalSection(&s->cs);
        size_t nl = s->inQueue.find(L"\r\n");
        bool got = (nl != std::wstring::npos);
        std::wstring line;
        if (got) { line = s->inQueue.substr(0, nl); s->inQueue.erase(0, nl + 2); }
        LeaveCriticalSection(&s->cs);
        if (got) { out = wideToUtf8(line.c_str(), (int)line.size()); return true; }
        if (!twWaitPumped(s, s->hInput)) return false;
    }
}
static bool twReadAll(void* h, std::string& out) {
    TwWin* s = (TwWin*)h; if (!s) return false;
    for (;;) {
        EnterCriticalSection(&s->cs);
        bool got = !s->inQueue.empty();
        std::wstring all;
        if (got) { all.swap(s->inQueue); }
        LeaveCriticalSection(&s->cs);
        if (got) {
            while (all.size() >= 2 && all.compare(all.size() - 2, 2, L"\r\n") == 0)
                all.resize(all.size() - 2);
            out = wideToUtf8(all.c_str(), (int)all.size());
            return true;
        }
        if (!twWaitPumped(s, s->hInput)) return false;
    }
}
static void twShow(void* h, int cmd) {
    TwWin* s = (TwWin*)h; if (!s) return;
    if (!s->hwnd && cmd != 0) { s->wantVisible = true; twStart(s); return; }  // reopen
    if (s->hwnd) SendMessageW(s->hwnd, TWM_SHOW, (WPARAM)cmd, 0);
}
static void twActivate(void* h) {
    TwWin* s = (TwWin*)h; if (s && s->hwnd) SendMessageW(s->hwnd, TWM_ACTIVATE, 0, 0);
}
static void twClose(void* h) {
    TwWin* s = (TwWin*)h; if (s && s->hwnd) PostMessageW(s->hwnd, TWM_QUIT, 0, 0);
}
static bool twIsClosed(void* h) {
    TwWin* s = (TwWin*)h;
    return !s || WaitForSingleObject(s->hClosed, 0) == WAIT_OBJECT_0;
}
static bool twIsVisible(void* h) {
    TwWin* s = (TwWin*)h;
    return s && s->hwnd && IsWindowVisible(s->hwnd) != 0;
}
static void twWaitForClose(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return;
    twWaitPumped(s, s->hClosed);
}
static void twSetTitle(void* h, const std::string& t) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return;
    std::wstring w = utf8ToWide(t); s->title = w;
    SendMessageW(s->hwnd, TWM_TITLE, (WPARAM)w.c_str(), 0);
}
static void twSetSize(void* h, int w, int ht) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return;
    s->wndW = w; s->wndH = ht;
    SendMessageW(s->hwnd, TWM_SIZE, (WPARAM)w, (LPARAM)ht);
}
static void twSetFont(void* h, const std::string& name, int size) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return;
    s->fontName = utf8ToWide(name); s->fontSize = size;
    SendMessageW(s->hwnd, TWM_FONT, 0, 0);
}
static void twSetWrap(void* h, bool on) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd || s->wordWrap == on) return;
    s->wordWrap = on; SendMessageW(s->hwnd, TWM_WRAP, 0, 0);
}
static void twSetShowInput(void* h, bool on) {
    TwWin* s = (TwWin*)h; if (!s || !s->hwnd) return;
    s->showInput = on; SendMessageW(s->hwnd, TWM_LAYOUT, 0, 0);
}
static void twSetEcho(void* h, bool on)   { TwWin* s = (TwWin*)h; if (s) s->echoInput = on; }
static void twSetSubmitEnter(void* h, bool on) { TwWin* s = (TwWin*)h; if (s) s->submitOnEnter = on; }
static bool twGetFlag(void* h, int which) {
    TwWin* s = (TwWin*)h; if (!s) return false;
    return which == 0 ? s->wordWrap : which == 1 ? s->showInput
         : which == 2 ? s->echoInput : s->submitOnEnter;
}
static void twDestroy(void* h) {
    TwWin* s = (TwWin*)h; if (!s) return;
    if (s->hwnd) PostMessageW(s->hwnd, TWM_QUIT, 0, 0);
    if (s->thread) { WaitForSingleObject(s->thread, 5000); CloseHandle(s->thread); }
    if (s->hReady)  CloseHandle(s->hReady);
    if (s->hInput)  CloseHandle(s->hInput);
    if (s->hClosed) CloseHandle(s->hClosed);
    DeleteCriticalSection(&s->cs);
    delete s;
}

// ---- Console control (Windows: Win32 console API) ---------------------------
// Deliberately not VT escapes: SetConsoleTextAttribute & friends work on every
// Windows version and are still honoured under Windows Terminal. VT is enabled
// as well, purely so escape sequences a script writes itself also render.
static HANDLE conOutH() { return GetStdHandle(STD_OUTPUT_HANDLE); }

static bool conAttached() {
    HANDLE h = conOutH();
    if (!h || h == INVALID_HANDLE_VALUE) return false;
    CONSOLE_SCREEN_BUFFER_INFO info;
    return GetConsoleScreenBufferInfo(h, &info) != 0;
}
static WORD conDefaultAttr() {
    static WORD attr = 0x07;
    static bool init = false;
    if (!init) {
        CONSOLE_SCREEN_BUFFER_INFO info;
        if (GetConsoleScreenBufferInfo(conOutH(), &info)) attr = info.wAttributes;
        // Enable VT for script-emitted escapes; ignore failure on legacy hosts.
        DWORD mode = 0;
        if (GetConsoleMode(conOutH(), &mode))
            SetConsoleMode(conOutH(), mode | 0x0004 /*ENABLE_VIRTUAL_TERMINAL_PROCESSING*/);
        init = true;
    }
    return attr;
}
// Only wait for a key when stdin really is the console. A redirected or piped
// stdin (scheduled task, service, CI) must never block on Pause/KeepOpen.
static bool conCanReadKeys() {
    HANDLE h = GetStdHandle(STD_INPUT_HANDLE);
    if (!h || h == INVALID_HANDLE_VALUE) return false;
    DWORD mode = 0;
    return GetConsoleMode(h, &mode) != 0;
}
static bool conOwnsWindow() {
    if (!conAttached()) return false;
    DWORD ids[2] = {0, 0};
    DWORD n = GetConsoleProcessList(ids, 2);
    return n == 1;          // only us attached -> the window closes when we exit
}
static void conApplyColors() {
    if (!conAttached()) return;
    WORD d = conDefaultAttr();
    WORD fg = (WORD)((g_conFg < 0) ? (WORD)(d & 0x0F) : (WORD)g_conFg);
    WORD bg = (WORD)((g_conBg < 0) ? (WORD)((d >> 4) & 0x0F) : (WORD)g_conBg);
    SetConsoleTextAttribute(conOutH(), (WORD)(fg | (WORD)(bg << 4)));
}
static void conResetColors() {
    g_conFg = -1; g_conBg = -1;
    if (!conAttached()) return;
    SetConsoleTextAttribute(conOutH(), conDefaultAttr());
}
static void conCls() {
    if (!conAttached()) return;
    HANDLE h = conOutH();
    CONSOLE_SCREEN_BUFFER_INFO info;
    if (!GetConsoleScreenBufferInfo(h, &info)) return;
    DWORD cells = (DWORD)info.dwSize.X * (DWORD)info.dwSize.Y;
    COORD home = {0, 0};
    DWORD done = 0;
    FillConsoleOutputCharacterW(h, L' ', cells, home, &done);
    FillConsoleOutputAttribute(h, info.wAttributes, cells, home, &done);
    SetConsoleCursorPosition(h, home);
}
static void conClearLine() {
    if (!conAttached()) return;
    HANDLE h = conOutH();
    CONSOLE_SCREEN_BUFFER_INFO info;
    if (!GetConsoleScreenBufferInfo(h, &info)) return;
    COORD start = {0, info.dwCursorPosition.Y};
    DWORD done = 0;
    FillConsoleOutputCharacterW(h, L' ', (DWORD)info.dwSize.X, start, &done);
    FillConsoleOutputAttribute(h, info.wAttributes, (DWORD)info.dwSize.X, start, &done);
    SetConsoleCursorPosition(h, start);
}
static void conMoveTo(int x, int y) {
    if (!conAttached()) return;
    if (x < 0) x = 0;
    if (y < 0) y = 0;
    COORD c = {(SHORT)x, (SHORT)y};
    SetConsoleCursorPosition(conOutH(), c);
}
static bool conGetCursor(int& x, int& y) {
    CONSOLE_SCREEN_BUFFER_INFO info;
    if (!GetConsoleScreenBufferInfo(conOutH(), &info)) return false;
    x = info.dwCursorPosition.X;
    y = info.dwCursorPosition.Y;
    return true;
}
static void conGetSize(int& cols, int& rows) {
    cols = 80; rows = 25;
    CONSOLE_SCREEN_BUFFER_INFO info;
    if (GetConsoleScreenBufferInfo(conOutH(), &info)) {
        cols = info.srWindow.Right - info.srWindow.Left + 1;
        rows = info.srWindow.Bottom - info.srWindow.Top + 1;
    }
}
static void conShowCursor(bool visible) {
    if (!conAttached()) return;
    CONSOLE_CURSOR_INFO ci;
    if (!GetConsoleCursorInfo(conOutH(), &ci)) return;
    ci.bVisible = visible ? TRUE : FALSE;
    SetConsoleCursorInfo(conOutH(), &ci);
}
static void conSetTitle(const std::string& t) {
    SetConsoleTitleW(utf8ToWide(t).c_str());
}
static std::string conGetTitle() {
    wchar_t buf[512];
    DWORD n = GetConsoleTitleW(buf, (DWORD)(sizeof(buf) / sizeof(buf[0])));
    if (n == 0) return std::string();
    return wideToUtf8(buf, (int)n);
}
static std::string conVkName(WORD vk) {
    switch (vk) {
        case VK_RETURN: return "{ENTER}";
        case VK_TAB:    return "{TAB}";
        case VK_ESCAPE: return "{ESC}";
        case VK_BACK:   return "{BACKSPACE}";
        case VK_DELETE: return "{DELETE}";
        case VK_INSERT: return "{INSERT}";
        case VK_HOME:   return "{HOME}";
        case VK_END:    return "{END}";
        case VK_PRIOR:  return "{PGUP}";
        case VK_NEXT:   return "{PGDN}";
        case VK_UP:     return "{UP}";
        case VK_DOWN:   return "{DOWN}";
        case VK_LEFT:   return "{LEFT}";
        case VK_RIGHT:  return "{RIGHT}";
        default: break;
    }
    if (vk >= VK_F1 && vk <= VK_F24) return conFnName((int)(vk - VK_F1) + 1);
    return std::string();
}
// One keypress, no Enter needed. Opens CONIN$ explicitly so it still works when
// stdin itself has been redirected.
static std::string conReadKey(bool fresh) {
    HANDLE h = CreateFileW(L"CONIN$", GENERIC_READ | GENERIC_WRITE,
                           FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr,
                           OPEN_EXISTING, 0, nullptr);
    if (h == INVALID_HANDLE_VALUE) return std::string();
    DWORD oldMode = 0;
    bool hadMode = GetConsoleMode(h, &oldMode) != 0;
    if (hadMode) SetConsoleMode(h, 0);          // raw: no line editing, no echo
    if (fresh) FlushConsoleInputBuffer(h);      // "press any key" must not see an earlier one
    std::string out; wchar_t pair[2] = {0, 0};
    for (;;) {
        INPUT_RECORD ir;
        DWORD n = 0;
        if (!ReadConsoleInputW(h, &ir, 1, &n) || n == 0) break;
        if (ir.EventType != KEY_EVENT || !ir.Event.KeyEvent.bKeyDown) continue;
        WORD vk = ir.Event.KeyEvent.wVirtualKeyCode;
        if (vk == VK_SHIFT || vk == VK_CONTROL || vk == VK_MENU || vk == VK_CAPITAL ||
            vk == VK_NUMLOCK || vk == VK_SCROLL || vk == VK_LWIN || vk == VK_RWIN) continue;
        std::string named = conVkName(vk);
        if (!named.empty()) { out = named; break; }
        wchar_t wc = ir.Event.KeyEvent.uChar.UnicodeChar;
        if (wc >= 1 && wc <= 26) { out = conCtrlName((unsigned char)wc); break; }
        if (wc >= 0xD800 && wc <= 0xDBFF) { pair[0] = wc; continue; }                 // the first half of an emoji
        if (pair[0] && wc >= 0xDC00 && wc <= 0xDFFF) { pair[1] = wc; out = wideToUtf8(pair, 2); break; }
        if (wc) { out = wideToUtf8(&wc, 1); break; }
    }
    if (hadMode) SetConsoleMode(h, oldMode);
    CloseHandle(h);
    return out;
}
#else  // ==================================================== POSIX platform layer
static std::string ansiToUtf8(const std::string& s) { return cp1252ToUtf8(s); }
static std::string utf8ToAnsi(const std::string& s) { return utf8ToCp1252(s); }

// ---- locale: a table, so behaviour stays predictable ----
static void localeApply(int lcid) {
    struct Row { int lcid; const char* dec; const char* thou; const char* cur; int curPos, curNeg; bool dayFirst; int firstDay, firstWeek; };
    static const Row rows[] = {
        {1033, ".", ",", "$", 0, 0, false, 1, 1},                    // en-US
        {2057, ".", ",", "\xC2\xA3", 0, 1, true, 2, 1},              // en-GB
        {2067, ",", ".", "\xE2\x82\xAC", 2, 12, true, 2, 2},         // nl-BE
        {1043, ",", ".", "\xE2\x82\xAC", 2, 12, true, 2, 2},         // nl-NL
        {1031, ",", ".", "\xE2\x82\xAC", 3, 8, true, 2, 2},          // de-DE
        {1036, ",", "\xE2\x80\xAF", "\xE2\x82\xAC", 3, 8, true, 2, 2}, // fr-FR
        {1040, ",", ".", "\xE2\x82\xAC", 3, 8, true, 2, 2},          // it-IT
        {3082, ",", ".", "\xE2\x82\xAC", 3, 8, true, 2, 2},          // es-ES
        {1041, ".", ",", "\xC2\xA5", 0, 1, false, 1, 1},              // ja-JP
    };
    int want = lcid ? lcid : 1033;                                   // no OS locale to consult here
    for (const Row& r : rows) {
        if (r.lcid != want) continue;
        g_loc.lcid = want; g_loc.decimalSep = r.dec; g_loc.thousandsSep = r.thou; g_loc.currencySym = r.cur;
        g_loc.currencyPos = r.curPos; g_loc.currencyNeg = r.curNeg; g_loc.dayFirst = r.dayFirst;
        g_loc.firstDay = r.firstDay; g_loc.firstWeek = r.firstWeek; g_loc.fromOS = lcid == 0;
        g_loc.currencyDecimal = r.dec; g_loc.currencyThousands = r.thou;
        return;
    }
    raiseErr(447, standardError(447));
}
static std::string osChr(long long n) {
    if (n < 0 || n > 255) errBadCall();
    return utf8Encode(n >= 0x80 && n <= 0x9F ? kCp1252High[n - 0x80] : (unsigned long)n);
}
static int osAsc(unsigned long c) {                                  // 63, a question mark, when the code page does not have it
    if (c < 0x80 || (c >= 0xA0 && c <= 0xFF)) return (int)c;
    for (int k = 0; k < 32; ++k) if (kCp1252High[k] == c) return 0x80 + k;
    return 63;
}
static bool localeByName(const std::string& name, int& lcid) {
    static const struct { const char* n; int id; } t[] = {{"en-us",1033},{"en-gb",2057},{"nl-be",2067},{"nl-nl",1043},{"de-de",1031},{"fr-fr",1036},{"it-it",1040},{"es-es",3082},
                                                          {"en",1033},{"nl",1043},{"de",1031},{"fr",1036},{"it",1040},{"es",3082}};
    for (auto& x : t) if (toLower(name) == x.n) { lcid = x.id; return true; }
    return false;
}
static int osTwoDigitYearMax() { return 2049; }
static const char* const kMonths[12] = {"January","February","March","April","May","June","July","August","September","October","November","December"};
static const char* const kDays[7] = {"Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"};
static std::string osMonthName(int mo, bool abbrev) { std::string m = kMonths[mo - 1]; return abbrev ? m.substr(0, 3) : m; }
static std::string osDayName(int idx, bool abbrev)  { std::string d = kDays[idx]; return abbrev ? d.substr(0, 3) : d; }

// Numbers as VarR8FromStr reads them: currency sign, thousands separators, a
// sign on either side, parentheses for negative, an exponent.
static int osParseNumber(const std::string& s, double& out) {
    size_t i = 0, z = s.size();
    bool neg = false, sign = false, paren = false, cur = false, dec = false, digits = false;
    std::string n;
    auto at = [&](const std::string& w) { return !w.empty() && s.compare(i, w.size(), w) == 0; };
    while (i < z) {
        if (isSpaceC(s[i])) ++i;
        else if ((s[i] == '-' || s[i] == '+') && !sign && !paren) { neg = s[i] == '-'; sign = true; ++i; }
        else if (s[i] == '(' && !sign && !paren) { paren = neg = true; ++i; }
        else if (at(g_loc.currencySym) && !cur) { cur = true; i += g_loc.currencySym.size(); }
        else break;
    }
    while (i < z) {
        if (isDigitC(s[i])) { n += s[i++]; digits = true; }
        else if (at(g_loc.decimalSep) && !dec) { dec = true; n += '.'; i += g_loc.decimalSep.size(); }
        else if (at(g_loc.thousandsSep) && digits) i += g_loc.thousandsSep.size();
        else break;
    }
    if (!digits) return 13;
    if (i < z && (s[i] == 'e' || s[i] == 'E')) {
        size_t k = i + 1; if (k < z && (s[k] == '+' || s[k] == '-')) ++k;
        if (k < z && isDigitC(s[k])) { n += 'e'; for (++i; i < k; ++i) n += s[i]; while (i < z && isDigitC(s[i])) n += s[i++]; }
    }
    while (i < z) {
        if (isSpaceC(s[i])) ++i;
        else if ((s[i] == '-' || s[i] == '+') && !sign && !paren) { neg = s[i] == '-'; sign = true; ++i; }
        else if (s[i] == ')' && paren) { paren = false; sign = true; ++i; }
        else if (at(g_loc.currencySym) && !cur) { cur = true; i += g_loc.currencySym.size(); }
        else break;
    }
    if (i < z || paren) return 13;
    out = std::strtod(n.c_str(), nullptr);
    if (!std::isfinite(out)) return 6;
    if (neg) out = -out;
    return 0;
}
static bool osParseCurrency(const std::string&, long long&) { return false; }        // toAmount will do
static double osMath(MathFn f, double x, double y) {
    switch (f) {
        case MathFn::Sin: return std::sin(x);   case MathFn::Cos: return std::cos(x);
        case MathFn::Atn: return std::atan(x);  case MathFn::Exp: return std::exp(x);
        case MathFn::Log: return std::log(x);   default:          return std::pow(x, y);
    }
}
// Dates in the shapes VarDateFromStr accepts, with English month names.
static int osParseDate(const std::string& s0, bool us, double& out) {
    std::string s = toLower(s0);
    struct Num { int v; size_t digits; };
    std::vector<Num> nums; std::vector<bool> beforeMonth;
    int month = 0, h = -1, mi = 0, se = 0; bool pm = false, am = false; size_t i = 0;
    auto number = [&](int& v, size_t& d) { size_t a = i; long n = 0; while (i < s.size() && isDigitC(s[i])) { n = std::min(n * 10 + (s[i] - '0'), 100000L); ++i; } v = (int)n; d = i - a; };
    bool dateSep = false, dots = false;
    while (i < s.size()) {
        char c = s[i];
        if (isSpaceC(c) || c == ',') { ++i; continue; }
        if (c == '/' || c == '-' || c == '.') { if (nums.empty() && !month) return 13; (c == '.' ? dots : dateSep) = true; ++i; continue; }
        if (isDigitC(c)) {
            int v; size_t d; number(v, d);
            size_t k = i; while (k < s.size() && s[k] == ' ') ++k;
            bool ampm = k + 1 < s.size() && (s[k] == 'a' || s[k] == 'p') && s[k + 1] == 'm';
            if (i < s.size() && s[i] == ':') {
                if (h >= 0) return 13;
                h = v; ++i; size_t dd; number(mi, dd); if (!dd || mi > 59) return 13;
                if (i < s.size() && s[i] == ':') { ++i; number(se, dd); if (!dd || se > 59) return 13; }
            } else if (ampm && h < 0) h = v;
            else nums.push_back({v, d});
            continue;
        }
        if (isAlphaC(c)) {
            size_t a = i; while (i < s.size() && isAlphaC(s[i])) ++i;
            std::string w = s.substr(a, i - a);
            if ((w == "am" || w == "pm" || w == "a" || w == "p") && h >= 0 && !am && !pm) { (w[0] == 'p' ? pm : am) = true; continue; }
            bool found = false;
            for (int m = 0; m < 12 && !found; ++m) {
                std::string full = toLower(kMonths[m]);
                if (w == full || w == full.substr(0, 3)) { if (month) return 13; month = m + 1; found = true; beforeMonth.assign(nums.size(), true); }
            }
            for (int d = 0; d < 7 && !found; ++d) { std::string full = toLower(kDays[d]); if (w == full || w == full.substr(0, 3)) found = true; }
            if (!found) return 13;
            continue;
        }
        return 13;
    }
    if (h >= 0) {
        if (am || pm) { if (h < 1 || h > 12) return 13; h = h % 12 + (pm ? 12 : 0); }
        if (h > 23) return 13;
    }
    if (dots && !dateSep && !month && nums.size() == 2 && h < 0) {      // 12.30 is a time
        if (nums[0].v > 23 || nums[1].v > 59) return 13;
        h = nums[0].v; mi = nums[1].v; nums.clear();
    }
    long secs = h < 0 ? 0 : h * 3600L + mi * 60L + se;
    if (nums.empty() && !month) { if (h < 0) return 13; out = timeFrac(secs); return 0; }
    int y = 0, mo = 0, d = 0;
    auto valid = [&](int yy, int mm, int dd) { yy = expandYear(yy); return mm >= 1 && mm <= 12 && yy >= 100 && yy <= 9999 && dd >= 1 && dd <= daysInMonth(yy, mm); };
    auto take = [&](int yy, int mm, int dd) { if (!valid(yy, mm, dd)) return false; y = expandYear(yy); mo = mm; d = dd; return true; };
    int thisYear = localNow().y;
    if (month) {
        if (nums.size() == 1) {
            if (nums[0].digits > 2 || nums[0].v > 31) { if (!take(nums[0].v, month, 1)) return 13; }
            else if (!take(thisYear, month, nums[0].v)) return 13;
        } else if (nums.size() == 2) {
            if (nums[0].digits > 2 ? !take(nums[0].v, month, nums[1].v) : (!take(nums[1].v, month, nums[0].v) && !take(nums[0].v, month, nums[1].v))) return 13;
        } else return 13;
    } else if (nums.size() == 3) {
        bool df = !us && g_loc.dayFirst;
        if (nums[0].digits > 2) { if (!take(nums[0].v, nums[1].v, nums[2].v) && !take(nums[0].v, nums[2].v, nums[1].v)) return 13; }
        else if (nums[2].digits == 2 && nums[0].v > 31) { if (!take(nums[0].v, nums[1].v, nums[2].v)) return 13; }
        else if (df ? (!take(nums[2].v, nums[1].v, nums[0].v) && !take(nums[2].v, nums[0].v, nums[1].v))
                    : (!take(nums[2].v, nums[0].v, nums[1].v) && !take(nums[2].v, nums[1].v, nums[0].v))) return 13;
    } else if (nums.size() == 2 && dateSep) {
        bool df = !us && g_loc.dayFirst;
        if (nums[1].digits > 2) { if (!take(nums[1].v, nums[0].v, 1)) return 13; }
        else if (df ? (!take(thisYear, nums[1].v, nums[0].v) && !take(thisYear, nums[0].v, nums[1].v))
                    : (!take(thisYear, nums[0].v, nums[1].v) && !take(thisYear, nums[1].v, nums[0].v))) return 13;
    } else return 13;
    out = makeSerial(y, mo, d, secs);
    return 0;
}
static std::string shortDate(const DateParts& p) {
    char b[40];
    if (g_loc.dayFirst) std::snprintf(b, sizeof b, "%d/%02d/%04d", p.d, p.mo, p.y); else std::snprintf(b, sizeof b, "%d/%d/%d", p.mo, p.d, p.y);
    return b;
}
static std::string longTime(const DateParts& p) {
    char b[40];
    if (g_loc.lcid == 1033) std::snprintf(b, sizeof b, "%d:%02d:%02d %s", p.h % 12 ? p.h % 12 : 12, p.mi, p.se, p.h < 12 ? "AM" : "PM");
    else std::snprintf(b, sizeof b, "%02d:%02d:%02d", p.h, p.mi, p.se);
    return b;
}
static std::string osDateToStr(double serial) {
    long day, secs; splitSerial(serial, day, secs);
    DateParts p = dateParts(serial);
    if (day == 0) return longTime(p);
    return secs == 0 ? shortDate(p) : shortDate(p) + " " + longTime(p);
}
static std::string osFormatDateTime(double serial, int fmt) {
    DateParts p = dateParts(serial); char b[96];
    switch (fmt) {
        case 1: {
            long day, secs; splitSerial(serial, day, secs);
            const char* wd = kDays[weekdayOf(day) - 1];
            if (g_loc.dayFirst) std::snprintf(b, sizeof b, "%s %d %s %d", wd, p.d, kMonths[p.mo - 1], p.y);
            else std::snprintf(b, sizeof b, "%s, %s %d, %d", wd, kMonths[p.mo - 1], p.d, p.y);
            return b;
        }
        case 2: return shortDate(p);
        case 3: return longTime(p);
        case 4: std::snprintf(b, sizeof b, "%02d:%02d", p.h, p.mi); return b;
        default: return osDateToStr(serial);
    }
}
static int textCompare(const std::string& a, const std::string& b) { return ops::sign(foldCase(a, false), foldCase(b, false)); }
static LocalNow localNow() {
    struct timeval tv; gettimeofday(&tv, nullptr);
    std::time_t t = tv.tv_sec; std::tm lt; localtime_r(&t, &lt);
    return {lt.tm_year + 1900, lt.tm_mon + 1, lt.tm_mday, lt.tm_hour, lt.tm_min, std::min(lt.tm_sec, 59), (double)tv.tv_usec / 1e6};
}

// ---- standard streams ----
static void rawWrite(int fd, const char* p, size_t n) { while (n) { ssize_t k = ::write(fd, p, n); if (k <= 0) { if (k < 0 && errno == EINTR) continue; return; } p += k; n -= (size_t)k; } }
static void outWrite(int which, const std::string& text) { rawWrite(which, text.data(), text.size()); }
static bool stdinRead(std::string& text) {
    static std::string part;                                         // the start of a character still incomplete
    char b[4096]; ssize_t n;
    do n = ::read(0, b, sizeof b); while (n < 0 && errno == EINTR);
    if (n <= 0) { text += part; part.clear(); return false; }
    std::string s = part + std::string(b, (size_t)n); part.clear();
    size_t cut = s.size();
    while (cut > 0 && s.size() - cut < 4 && ((unsigned char)s[cut - 1] & 0xC0) == 0x80) --cut;
    if (cut > 0 && (unsigned char)s[cut - 1] >= 0xC0 && cut - 1 + u8Step((unsigned char)s[cut - 1]) > s.size()) { part = s.substr(cut - 1); s.resize(cut - 1); }
    text += isValidUtf8(s) ? s : ansiToUtf8(s);
    return true;
}
static void sleepMs(long long ms) {
    if (ms <= 0) return;
    struct timespec ts; ts.tv_sec = (time_t)(ms / 1000); ts.tv_nsec = (long)((ms % 1000) * 1000000L);
    while (nanosleep(&ts, &ts) == -1 && errno == EINTR) { }
}
static std::string hostExePath() {
    char buf[4096]; ssize_t n = ::readlink("/proc/self/exe", buf, sizeof buf - 1);
    return n <= 0 ? std::string() : std::string(buf, (size_t)n);
}

// ---- processes ----
static std::string childText(const std::string& b)  { return isValidUtf8(b) ? b : ansiToUtf8(b); }
static std::string childBytes(const std::string& t) { return t; }
struct PosixChild : ChildProcess {
    pid_t pid = -1; int in = -1, fd[3] = {-1, -1, -1}; std::string buf[3]; int status = 0; bool gone = false;
    ~PosixChild() override { closeInput(); for (int k = 1; k < 3; ++k) if (fd[k] >= 0) ::close(fd[k]); poll(); }
    void poll() { if (!gone && pid > 0) { int st; if (waitpid(pid, &st, WNOHANG) == pid) { gone = true; status = WIFEXITED(st) ? WEXITSTATUS(st) : 128 + WTERMSIG(st); } } }
    // Both pipes are drained whichever one is asked for, so the child cannot
    // block on the other.
    bool read(int which, std::string& bytes) override {
        while (buf[which].empty()) {
            if (fd[which] < 0) return false;
            struct pollfd pf[2]; int n = 0, id[2];
            for (int k = 1; k < 3; ++k) if (fd[k] >= 0) { pf[n].fd = fd[k]; pf[n].events = POLLIN; pf[n].revents = 0; id[n++] = k; }
            if (::poll(pf, (nfds_t)n, -1) < 0 && errno != EINTR) return false;
            for (int j = 0; j < n; ++j) if (pf[j].revents) {
                char b[8192]; ssize_t k = ::read(pf[j].fd, b, sizeof b);
                if (k > 0) buf[id[j]].append(b, (size_t)k); else { ::close(fd[id[j]]); fd[id[j]] = -1; }
            }
        }
        bytes.swap(buf[which]); buf[which].clear();
        return true;
    }
    void write(const std::string& b) override { if (in >= 0) rawWrite(in, b.data(), b.size()); }
    void closeInput() override { if (in >= 0) { ::close(in); in = -1; } }
    bool running() override { poll(); return !gone; }
    int exitCode() override { poll(); return status; }
    long id() override { return pid; }
    void terminate() override { if (!gone) ::kill(pid, SIGTERM); for (int k = 0; k < 200 && running(); ++k) sleepMs(5); }
};
static std::shared_ptr<ChildProcess> processStart(const std::string& cmd) {
    signal(SIGPIPE, SIG_IGN);
    auto c = std::make_shared<PosixChild>();
    int p[3][2];
    for (auto& q : p) if (pipe(q) != 0) raiseErr(17, "Can't start '" + cmd + "'");
    c->pid = fork();
    if (c->pid == 0) {
        dup2(p[0][0], 0); dup2(p[1][1], 1); dup2(p[2][1], 2);
        for (auto& q : p) { ::close(q[0]); ::close(q[1]); }
        execl("/bin/sh", "sh", "-c", cmd.c_str(), (char*)nullptr);
        _exit(127);
    }
    ::close(p[0][0]); ::close(p[1][1]); ::close(p[2][1]);
    if (c->pid < 0) raiseErr(17, "Can't start '" + cmd + "'");
    c->in = p[0][1]; c->fd[1] = p[1][0]; c->fd[2] = p[2][0];
    return c;
}
static int processRun(const std::string& cmd, int, bool, bool wait) {
    pid_t pid = fork();
    if (pid == 0) { if (!wait) setsid(); execl("/bin/sh", "sh", "-c", cmd.c_str(), (char*)nullptr); _exit(127); }
    if (pid < 0) raiseErr(17, "Can't start '" + cmd + "'");
    if (!wait) return 0;
    int st = 0; while (waitpid(pid, &st, 0) < 0 && errno == EINTR) { }
    return WIFEXITED(st) ? WEXITSTATUS(st) : 128 + WTERMSIG(st);
}
static bool envGet(const std::string&, const std::string& name, std::string& out) { const char* v = getenv(name.c_str()); if (v) out = v; return v != nullptr; }
static void envSet(const std::string&, const std::string& name, const std::string* v) { if (v) setenv(name.c_str(), v->c_str(), 1); else unsetenv(name.c_str()); }
static std::vector<std::string> envAll(const std::string&) { std::vector<std::string> v; for (char** e = environ; e && *e; ++e) v.push_back(*e); return v; }

// ---- files ----
static bool samePath(const std::string& a, const std::string& b) { std::error_code ec; return fs::equivalent(U8(a), U8(b), ec) && !ec; }
static std::string fullPathName(const std::string& p) {
    std::error_code ec;
    fs::path q = fs::absolute(U8(p), ec);
    return ec ? std::string() : P8(q.lexically_normal());
}
static std::error_code copyOneFile(const std::string& from, const std::string& to) { std::error_code ec; fs::copy_file(U8(from), U8(to), fs::copy_options::overwrite_existing, ec); return ec; }
static std::error_code moveItem(const std::string& from, const std::string& to) { std::error_code ec; fs::rename(U8(from), U8(to), ec); return ec; }
static std::error_code makeOneFolder(const std::string& p) { std::error_code ec; fs::create_directory(U8(p), ec); return ec; }
static std::error_code removeItem(const std::string& p, bool) { std::error_code ec; fs::remove(U8(p), ec); return ec; }
static int itemKind(const std::string& p) { std::error_code ec; fs::file_status s = fs::status(U8(p), ec); return !fs::exists(s) ? 0 : fs::is_directory(s) ? 2 : 1; }
static bool isBadName(const std::string&) { return false; }
static bool isLink(const std::string& p) { std::error_code ec; return fs::is_symlink(U8(p), ec); }
static std::error_code listFolder(const std::string& dir, std::vector<DirItem>& out) {
    std::error_code ec, e;
    for (fs::directory_iterator it(U8(dir.empty() ? "." : dir), ec), end; !ec && it != end; it.increment(ec)) {
        DirItem i;
        i.name = P8(it->path().filename()); i.link = it->is_symlink(e); i.dir = it->is_directory(e);
        if (!i.dir) { auto n = it->file_size(e); if (!e) i.size = (double)n; }
        out.push_back(std::move(i));
    }
    return ec;
}
static void setCurrentFolder(const std::string& p) {
    std::error_code ec; fs::current_path(U8(p), ec);
    if (ec) throw AmberError((long)(int32_t)0x80070002, "The system cannot find the file specified: '" + p + "'");
}
static FILE* openForWriting(const std::string& p, bool append) { return std::fopen(p.c_str(), append ? "ab" : "wb"); }
static FILE* openForReading(const std::string& p) { return std::fopen(p.c_str(), "rb"); }
static std::string nameOnDisk(const std::string& p) { return path::fileName(p); }
static double fileSize(const std::string& p) { std::error_code ec; auto n = fs::file_size(U8(p), ec); return ec ? 0 : (double)n; }
static bool fileTimes(const std::string& path, double t[3]) {
    struct stat st; if (::stat(path.c_str(), &st) != 0) return false;
    std::time_t src[3] = {st.st_ctime, st.st_atime, st.st_mtime};
    for (int k = 0; k < 3; ++k) { std::tm lt; localtime_r(&src[k], &lt); t[k] = makeSerial(lt.tm_year + 1900, lt.tm_mon + 1, lt.tm_mday, lt.tm_hour * 3600L + lt.tm_min * 60L + std::min(lt.tm_sec, 59)); }
    return true;
}
static long fileAttributes(const std::string& p) {
    struct stat st; if (::stat(p.c_str(), &st) != 0) return 0;
    std::string n = path::fileName(p);
    return (S_ISDIR(st.st_mode) ? 16 : 0) | ((st.st_mode & 0222) ? 0 : 1) | (n.size() > 1 && n[0] == '.' ? 2 : 0);
}
static void setFileAttributes(const std::string& p, long attr) {
    struct stat st; if (::stat(p.c_str(), &st) != 0) noFile(p);
    ::chmod(p.c_str(), (attr & 1) ? (st.st_mode & ~0222u) : (st.st_mode | 0200u));
}
static std::string fileTypeName(const std::string& p, bool dir) { std::string e = foldCase(path::extension(p), true); return dir ? "File Folder" : e.empty() ? "File" : e + " File"; }
static std::string shortPath(const std::string& p) { return p; }
static std::string fileVersion(const std::string&) { return std::string(); }
static std::string windowsFolder(int which) { std::error_code ec; return which == 2 ? path::trimmed(P8(fs::temp_directory_path(ec))) : which == 1 ? "/usr/bin" : "/usr"; }
static DriveInfo driveInfo(const std::string& root) {
    DriveInfo d; std::error_code ec;
    if (root != "/") return d;
    auto s = fs::space("/", ec);
    d.exists = d.ready = !ec; d.type = 2; d.total = (double)s.capacity; d.freeAll = (double)s.free; d.freeUser = (double)s.available; d.fsName = "POSIX";
    return d;
}
static std::vector<std::string> driveRoots() { return {"/"}; }
static bool setVolumeLabel(const std::string&, const std::string&) { return false; }

// ---- what only Windows has ----
[[noreturn]] static void onlyWindows(const char* what) { raiseErr(429, std::string(what) + " requires the Windows build of Amber"); }
static Value createComObject(const std::string& id, const std::string&) { raiseErr(429, "ActiveX component can't create object: '" + id + "'"); }
static void connectEvents(const Value&, const std::string&, const std::string&) { raiseErr(429, "ActiveX components need Windows"); }
static void disconnectEvents(const Value*) {}
static Value getComObject(const std::string& p, bool, const std::string&) { raiseErr(429, "ActiveX component can't create object: '" + p + "'"); }
static Value loadPicture(const std::string&) { onlyWindows("LoadPicture"); }
bool Interpreter::sameObject(const Value& a, const Value& b) { return a.ref == b.ref; }
static Value regRead(const std::string&)  { onlyWindows("RegRead"); }
static void regWrite(const std::string&, const Value&, const std::string&) { onlyWindows("RegWrite"); }
static void regDelete(const std::string&) { onlyWindows("RegDelete"); }
static std::vector<std::string> specialFolderNames() { onlyWindows("SpecialFolders"); }
static std::string specialFolder(const std::string&) { onlyWindows("SpecialFolders"); }
static ObjectPtr makeShortcut(const std::string&) { onlyWindows("CreateShortcut"); }
static bool appActivate(const Value&) { onlyWindows("AppActivate"); }
static bool logEvent(int, const std::string&) { onlyWindows("LogEvent"); }
static void sendKeys(const std::string&) { onlyWindows("SendKeys"); }
static ObjectPtr makeMouseObj()    { onlyWindows("Mouse"); }
static ObjectPtr makeScreenObj()   { onlyWindows("Screen"); }
static ObjectPtr makeKeyboardObj() { onlyWindows("Keyboard"); }
static ObjectPtr makeClipboardObj(){ onlyWindows("Clipboard"); }
static bool soundPlay(const std::string&, bool) { onlyWindows("Sound.Play"); }
static void soundStop() { onlyWindows("Sound.Stop"); }
static void soundBeep(int, int) { onlyWindows("Sound.Beep"); }
// TextWindow is a desktop window, so the POSIX build reports rather than pretends.
[[noreturn]] static void twUnavailable() {
    raiseErr(429, "TextWindow requires the Windows build of Amber");
}
static void* twOpen(const TwOpts&)                 { twUnavailable(); }
static void  twWrite(void*, const std::string&)    { twUnavailable(); }
static std::string twGetText(void*)                { twUnavailable(); }
static void  twSetText(void*, const std::string&)  { twUnavailable(); }
static void  twClear(void*)                        { twUnavailable(); }
static std::string twGetInput(void*)               { twUnavailable(); }
static void  twSetInput(void*, const std::string&) { twUnavailable(); }
static void  twClearInput(void*)                   { twUnavailable(); }
static bool  twHasInput(void*)                     { twUnavailable(); }
static bool  twReadLine(void*, std::string&)       { twUnavailable(); }
static bool  twReadAll(void*, std::string&)        { twUnavailable(); }
static void  twShow(void*, int)                    { twUnavailable(); }
static void  twActivate(void*)                     { twUnavailable(); }
static void  twClose(void*)                        { twUnavailable(); }
static bool  twIsClosed(void*)                     { return true; }
static bool  twIsVisible(void*)                    { return false; }
static void  twWaitForClose(void*)                 { twUnavailable(); }
static void  twSetTitle(void*, const std::string&) { twUnavailable(); }
static void  twSetSize(void*, int, int)            { twUnavailable(); }
static void  twSetFont(void*, const std::string&, int) { twUnavailable(); }
static void  twSetWrap(void*, bool)                { twUnavailable(); }
static void  twSetShowInput(void*, bool)           { twUnavailable(); }
static void  twSetEcho(void*, bool)                { twUnavailable(); }
static void  twSetSubmitEnter(void*, bool)         { twUnavailable(); }
static bool  twGetFlag(void*, int)                 { twUnavailable(); }
static void  twDestroy(void*)                      { }
// ---- Console control (POSIX: ANSI/VT escapes + termios) ----------------------
// Windows console attribute numbers (1=blue, 2=green, 4=red) are not the ANSI
// order (1=red, 2=green, 4=blue), so translate through this table.
static const int kAnsiFromWinColor[8] = {0, 4, 2, 6, 1, 5, 3, 7};
static std::string g_conTitle;

static bool conAttached() { return isatty(STDOUT_FILENO) != 0; }

static bool conCanReadKeys() { return isatty(STDIN_FILENO) != 0; }

// A terminal emulator's window belongs to the shell, not to us, so there is
// nothing to keep open: KeepOpen is a no-op on POSIX by design.
static bool conOwnsWindow() { return false; }

static void conApplyColors() {
    if (!conAttached()) return;
    if (g_conFg < 0 && g_conBg < 0) { outWrite(1, "\033[0m"); return; }
    std::string seq = "\033[";
    bool first = true;
    if (g_conFg >= 0) {
        int base = (g_conFg & 8) ? 90 : 30;
        seq += std::to_string(base + kAnsiFromWinColor[g_conFg & 7]);
        first = false;
    }
    if (g_conBg >= 0) {
        if (!first) seq += ";";
        int base = (g_conBg & 8) ? 100 : 40;
        seq += std::to_string(base + kAnsiFromWinColor[g_conBg & 7]);
    }
    seq += "m";
    outWrite(1, seq);
}
static void conResetColors() {
    g_conFg = -1; g_conBg = -1;
    if (conAttached()) { outWrite(1, "\033[0m"); }
}
static void conCls() {
    if (!conAttached()) return;
    outWrite(1, "\033[2J\033[H");
}
static void conClearLine() {
    if (!conAttached()) return;
    outWrite(1, "\r\033[2K");
}
static void conMoveTo(int x, int y) {
    if (!conAttached()) return;
    if (x < 0) x = 0;
    if (y < 0) y = 0;
    outWrite(1, "\033[" + std::to_string(y + 1) + ";" + std::to_string(x + 1) + "H");   // ANSI is 1-based
}
static void conGetSize(int& cols, int& rows) {
    cols = 80; rows = 25;
    struct winsize ws;
    if (ioctl(STDOUT_FILENO, TIOCGWINSZ, &ws) == 0 && ws.ws_col > 0) {
        cols = (int)ws.ws_col;
        rows = (int)ws.ws_row;
    }
}
static void conShowCursor(bool visible) {
    if (!conAttached()) return;
    outWrite(1, (visible ? "\033[?25h" : "\033[?25l"));
}
static void conSetTitle(const std::string& t) {
    g_conTitle = t;
    if (conAttached()) { outWrite(1, "\033]0;" + t + "\a"); }
}
// Terminals give no way to read the title back, so report what we last set.
static std::string conGetTitle() { return g_conTitle; }

// Open the controlling terminal for key input even if stdin was redirected.
static int conTtyFd(bool& needClose) {
    needClose = false;
    if (isatty(STDIN_FILENO)) return STDIN_FILENO;
    int fd = ::open("/dev/tty", O_RDONLY);
    if (fd >= 0) { needClose = true; return fd; }
    return -1;
}
static std::string conAnsiSeqName(const char* seq, int n) {
    if (n <= 0) return "{ESC}";
    std::string s(seq, (size_t)n);
    if (s == "[A") return "{UP}";
    if (s == "[B") return "{DOWN}";
    if (s == "[C") return "{RIGHT}";
    if (s == "[D") return "{LEFT}";
    if (s == "[H" || s == "[1~" || s == "OH") return "{HOME}";
    if (s == "[F" || s == "[4~" || s == "OF") return "{END}";
    if (s == "[2~") return "{INSERT}";
    if (s == "[3~") return "{DELETE}";
    if (s == "[5~") return "{PGUP}";
    if (s == "[6~") return "{PGDN}";
    static const struct { const char* seq; int fn; } fkeys[] = {
        {"OP", 1}, {"OQ", 2}, {"OR", 3}, {"OS", 4}, {"[15~", 5}, {"[17~", 6},
        {"[18~", 7}, {"[19~", 8}, {"[20~", 9}, {"[21~", 10}, {"[23~", 11}, {"[24~", 12},
    };
    for (const auto& f : fkeys) if (s == f.seq) return conFnName(f.fn);
    return "{ESC}";
}
static std::string conReadKey(bool) {
    bool needClose = false;
    int fd = conTtyFd(needClose);
    if (fd < 0) return std::string();
    struct termios oldt, raw;
    if (tcgetattr(fd, &oldt) != 0) { if (needClose) ::close(fd); return std::string(); }
    raw = oldt;
    raw.c_lflag &= (tcflag_t)~(ICANON | ECHO);
    raw.c_cc[VMIN] = 1;
    raw.c_cc[VTIME] = 0;
    tcsetattr(fd, TCSANOW, &raw);
    std::string out;
    unsigned char c = 0;
    if (::read(fd, &c, 1) == 1) {
        if (c == 0x1b) {                       // escape: grab the rest of the sequence
            struct termios peek = raw;
            peek.c_cc[VMIN] = 0;
            peek.c_cc[VTIME] = 1;              // 100 ms, enough for a local terminal
            tcsetattr(fd, TCSANOW, &peek);
            char seq[8];
            ssize_t got = ::read(fd, seq, sizeof(seq));
            out = conAnsiSeqName(seq, (int)got);
        } else if (c == '\r' || c == '\n') out = "{ENTER}";
        else if (c == '\t')                out = "{TAB}";
        else if (c == 0x7f || c == 0x08)   out = "{BACKSPACE}";
        else if (c >= 1 && c <= 26)        out = conCtrlName(c);
        else if (c < 32)                   out = "{ESC}";
        else if (c < 0x80)                 out = std::string(1, (char)c);
        else {
            // UTF-8 lead byte: pull in the continuation bytes so emoji and
            // accented characters come back as one whole character.
            int extra = (c >= 0xF0) ? 3 : (c >= 0xE0) ? 2 : 1;
            out = std::string(1, (char)c);
            struct termios peek = raw;
            peek.c_cc[VMIN] = 0;
            peek.c_cc[VTIME] = 1;
            tcsetattr(fd, TCSANOW, &peek);
            char more[4];
            ssize_t got = ::read(fd, more, (size_t)extra);
            if (got > 0) out.append(more, (size_t)got);
        }
    }
    tcsetattr(fd, TCSANOW, &oldt);
    if (needClose) ::close(fd);
    return out;
}
// Ask the terminal where the cursor is (ESC[6n) and parse the ESC[row;colR reply.
static bool conGetCursor(int& x, int& y) {
    if (!conAttached()) return false;
    bool needClose = false;
    int fd = conTtyFd(needClose);
    if (fd < 0) return false;
    struct termios oldt, raw;
    if (tcgetattr(fd, &oldt) != 0) { if (needClose) ::close(fd); return false; }
    raw = oldt;
    raw.c_lflag &= (tcflag_t)~(ICANON | ECHO);
    raw.c_cc[VMIN] = 0;
    raw.c_cc[VTIME] = 2;                     // 200 ms cap, never blocks forever
    tcsetattr(fd, TCSANOW, &raw);
    outWrite(1, "\033[6n");
    std::string reply;
    char ch = 0;
    while (reply.size() < 32 && ::read(fd, &ch, 1) == 1) {
        reply += ch;
        if (ch == 'R') break;
    }
    tcsetattr(fd, TCSANOW, &oldt);
    if (needClose) ::close(fd);
    int row = 0, col = 0;
    if (std::sscanf(reply.c_str(), "\033[%d;%dR", &row, &col) == 2) {
        x = col - 1;                          // ANSI is 1-based, Amber is 0-based
        y = row - 1;
        return true;
    }
    return false;
}
#endif

// ============================================================ dialogs and messages
#ifndef _WIN32
// No native dialogs here, so everything goes through the terminal.
namespace ui {
    void echo(const std::string& t) { outWrite(1, t + "\n"); }
    long msgBox(const std::string& p, long, const std::string& title, double) {
        outWrite(1, (title.empty() ? std::string() : "[" + title + "] ") + p + "\n");
        return 1;                                                    // OK
    }
    bool inputBox(const std::string& p, const std::string& title, const std::string& def, std::string& out, bool, long, long) {
        outWrite(2, (title.empty() ? std::string() : "[" + title + "] ") + p + " ");
        TextSource& in = stdinSource();
        out = in.atEnd() ? def : in.readLine();
        return true;
    }
    void error(const std::string& t) { outWrite(2, t + "\n"); }
}
#else
// MsgBox and InputBox are real dialogs under both hosts. Echo is host-specific:
//   amber.exe  (console)   writes to the console
//   amberw.exe (windowed)  writes to the console it was started from or to the
//                          file its output is redirected to; without either it
//                          shows a dialog
#ifdef AMBER_GUI
static bool g_hasConsole = false;    // set by WinMain
#else
static const bool g_hasConsole = true;
#endif
namespace ui {
    // Popup's time limit: a timer that ends the message box by asking its loop to quit.
    static bool g_timedOut = false;
    static void CALLBACK tooLate(HWND, UINT, UINT_PTR, DWORD) { g_timedOut = true; PostQuitMessage(0); }
    static int boxFor(const std::wstring& text, const std::wstring& title, UINT flags, double secs) {
        g_timedOut = false;
        UINT_PTR timer = secs > 0 ? SetTimer(nullptr, 0, (UINT)std::min(secs * 1000, 2147483647.0), tooLate) : 0;
        int r = MessageBoxW(nullptr, text.c_str(), title.c_str(), flags | MB_SETFOREGROUND);
        if (timer) KillTimer(nullptr, timer);
        if (!g_timedOut) return r;
        MSG m; PeekMessageW(&m, nullptr, WM_QUIT, WM_QUIT, PM_REMOVE);         // the box is gone; the script goes on
        return -1;
    }
    long msgBox(const std::string& p, long flags, const std::string& title, double secs) {
        int r = boxFor(utf8ToWide(p), utf8ToWide(title.empty() ? std::string("Amber") : title), (UINT)flags, secs);
        if (r == 0) errBadCall();                                    // a combination of buttons that does not exist
        return r;
    }

    // InputBox uses an in-memory dialog template, so the dialog manager handles
    // Tab, Enter, Esc and focus.
    struct InputCtx { std::wstring text; bool ok, hasPos; long x, y; };
    static const WORD ID_TEXT = 999, ID_EDIT = 1000;

    static INT_PTR CALLBACK inputProc(HWND h, UINT m, WPARAM w, LPARAM l) {
        InputCtx* c = m == WM_INITDIALOG ? (InputCtx*)l : (InputCtx*)GetWindowLongPtrW(h, GWLP_USERDATA);
        if (m == WM_INITDIALOG) {
            SetWindowLongPtrW(h, GWLP_USERDATA, (LONG_PTR)c);
            HWND text = GetDlgItem(h, ID_TEXT), edit = GetDlgItem(h, ID_EDIT);
            // Grow the dialog when the prompt needs more room than the template gives.
            RECT tr; GetClientRect(text, &tr); RECT need2 = tr;
            HDC dc = GetDC(text); HGDIOBJ old = SelectObject(dc, (HGDIOBJ)SendMessageW(text, WM_GETFONT, 0, 0));
            int len = GetWindowTextLengthW(text); std::wstring t((size_t)len + 1, L'\0'); GetWindowTextW(text, &t[0], len + 1);
            DrawTextW(dc, t.c_str(), len, &need2, DT_CALCRECT | DT_WORDBREAK | DT_NOPREFIX | DT_EXPANDTABS);
            SelectObject(dc, old); ReleaseDC(text, dc);
            RECT wr, work; GetWindowRect(h, &wr); SystemParametersInfoW(SPI_GETWORKAREA, 0, &work, 0);
            long more = std::min(need2.bottom - tr.bottom, (work.bottom - work.top) - (wr.bottom - wr.top));
            if (more < 0) more = 0;
            if (more) {
                SetWindowPos(text, nullptr, 0, 0, tr.right, tr.bottom + more, SWP_NOMOVE | SWP_NOZORDER);
                for (int id : {(int)ID_EDIT, IDOK, IDCANCEL}) {
                    HWND q = GetDlgItem(h, id); RECT r; GetWindowRect(q, &r); POINT p = {r.left, r.top}; ScreenToClient(h, &p);
                    SetWindowPos(q, nullptr, p.x, p.y + more, 0, 0, SWP_NOSIZE | SWP_NOZORDER);
                }
            }
            HDC sd = GetDC(nullptr); int dx = GetDeviceCaps(sd, LOGPIXELSX), dy = GetDeviceCaps(sd, LOGPIXELSY); ReleaseDC(nullptr, sd);
            long x = c->hasPos ? c->x * dx / 1440 : wr.left, y = c->hasPos ? c->y * dy / 1440 : wr.top - more / 2;      // positions come in twips
            SetWindowPos(h, nullptr, (int)x, (int)y, wr.right - wr.left, (int)(wr.bottom - wr.top + more), SWP_NOZORDER);
            SetWindowTextW(edit, c->text.c_str());
            SetForegroundWindow(h);
            SetFocus(edit); SendMessageW(edit, EM_SETSEL, 0, -1);
            return FALSE;                                            // the focus is set already
        }
        if (m == WM_COMMAND && LOWORD(w) == IDOK) {
            HWND edit = GetDlgItem(h, ID_EDIT); int n = GetWindowTextLengthW(edit);
            c->text.assign((size_t)n + 1, L'\0');
            GetWindowTextW(edit, &c->text[0], n + 1); c->text.resize((size_t)n);
            c->ok = true; EndDialog(h, IDOK); return TRUE;
        }
        if (m == WM_COMMAND && LOWORD(w) == IDCANCEL) { EndDialog(h, IDCANCEL); return TRUE; }
        return FALSE;
    }
    struct Template {
        std::vector<WORD> b;
        void d(DWORD v) { b.push_back(LOWORD(v)); b.push_back(HIWORD(v)); }
        void s(const std::wstring& t) { for (wchar_t c : t) if (c) b.push_back((WORD)c); b.push_back(0); }
        void item(DWORD style, WORD x, WORD y, WORD cx, WORD cy, WORD id, WORD cls, const std::wstring& t) {
            if (b.size() & 1) b.push_back(0);                        // each item starts on a DWORD
            d(style | WS_CHILD | WS_VISIBLE); d(0);
            for (WORD v : {x, y, cx, cy, id, (WORD)0xFFFF, cls}) b.push_back(v);
            s(t); b.push_back(0);
        }
    };
    bool inputBox(const std::string& prompt, const std::string& title, const std::string& def, std::string& out, bool hasPos, long x, long y) {
        InputCtx c = {utf8ToWide(def), false, hasPos, x, y};
        Template t;
        t.d(DS_MODALFRAME | DS_SETFONT | DS_CENTER | DS_SETFOREGROUND | WS_POPUP | WS_CAPTION | WS_SYSMENU); t.d(0);
        for (WORD v : {4, 0, 0, 240, 100, 0, 0}) t.b.push_back(v);   // items, position, size, no menu, default class
        t.s(utf8ToWide(title.empty() ? std::string("Amber") : title));
        t.b.push_back(8); t.s(L"MS Shell Dlg");
        t.item(SS_LEFT | SS_NOPREFIX, 7, 7, 226, 40, ID_TEXT, 0x0082, utf8ToWide(prompt));
        t.item(ES_AUTOHSCROLL | WS_BORDER | WS_TABSTOP, 7, 50, 226, 14, ID_EDIT, 0x0081, L"");
        t.item(BS_DEFPUSHBUTTON | WS_TABSTOP, 128, 74, 50, 16, IDOK, 0x0080, L"OK");
        t.item(BS_PUSHBUTTON | WS_TABSTOP, 183, 74, 50, 16, IDCANCEL, 0x0080, L"Cancel");
        t.b.push_back(0);
        if (DialogBoxIndirectParamW(GetModuleHandleW(nullptr), (LPCDLGTEMPLATEW)t.b.data(), nullptr, inputProc, (LPARAM)&c) != IDOK || !c.ok) return false;
        out = wideToUtf8(c.text.data(), c.text.size());
        return true;
    }
    void echo(const std::string& t) { if (g_hasConsole) outWrite(1, t + kEol); else boxFor(utf8ToWide(t), L"Amber", MB_OK, 0); }
    void error(const std::string& t) {
        if (g_hasConsole) { std::string s; for (char ch : t) { if (ch == '\n') s += kEol; else s += ch; } outWrite(2, s + kEol); }
        else boxFor(utf8ToWide(t), L"Amber error", MB_OK | MB_ICONERROR, 0);
    }
}
#endif

// ============================================================ standalone executables
// A built program is a copy of the interpreter carrying the script: on Windows
// as a resource (RT_RCDATA, "AMBERSCRIPT"), which survives a later change of
// icon with a resource editor; elsewhere appended to the file, followed by its
// length and a marker.
static const char kPayloadMagic[] = "AMBER.PAYLOAD.1";
static const size_t kMagicLen = sizeof(kPayloadMagic) - 1;

// The script with every Include spliced in, since the files will not be there
// when the program runs somewhere else.
static std::string spliceIncludes(const std::string& path, std::set<std::string>& seen) {
    std::string raw;
    if (!readFileBytes(path, raw)) raiseErr(53, "cannot open '" + path + "'");
    seen.insert(includeKey(path));
    std::string text = decodeText(raw), out;
    std::vector<Token> t = Lexer(text, 0).tokenize();
    if (definesInclude(t)) return text;
    size_t at = 0;
    for (size_t i = 0; i + 1 < t.size(); ++i) {
        bool starts = i == 0 || t[i - 1].kind == Tok::Eol || t[i - 1].kind == Tok::Colon;
        if (!starts || t[i].kind != Tok::Ident || t[i].bracketed || t[i].lower != "include" || t[i + 1].kind != Tok::String) continue;
        out += text.substr(at, t[i].off - at);
        std::string file = includePath(t[i + 1].text, path::parent(path));
        if (!seen.count(includeKey(file))) out += "\n' --- " + t[i + 1].text + " ---\n" + spliceIncludes(file, seen) + "\n";
        at = t[i + 1].end;
    }
    return out + text.substr(at);
}

#ifdef _WIN32
static bool loadScriptResource(std::string& out) {
    HRSRC r = FindResourceW(nullptr, L"AMBERSCRIPT", (LPCWSTR)RT_RCDATA);
    HGLOBAL g = r ? LoadResource(nullptr, r) : nullptr;
    const char* p = g ? (const char*)LockResource(g) : nullptr;
    if (!p) return false;
    out.assign(p, SizeofResource(nullptr, r));                       // mapped by the loader; never touches the disk
    return !out.empty();
}
struct ResName { bool isId; WORD id; std::wstring name; WORD lang; LPCWSTR type; LPCWSTR ptr() const { return isId ? MAKEINTRESOURCEW(id) : name.c_str(); } };
static BOOL CALLBACK resLang(HMODULE, LPCWSTR type, LPCWSTR name, WORD lang, LONG_PTR p) {
    ResName r; r.isId = IS_INTRESOURCE(name); r.id = r.isId ? (WORD)(ULONG_PTR)name : (WORD)0; if (!r.isId) r.name = name; r.lang = lang; r.type = type;
    ((std::vector<ResName>*)p)->push_back(r);
    return TRUE;
}
static BOOL CALLBACK resName(HMODULE m, LPCWSTR type, LPWSTR name, LONG_PTR p) { EnumResourceLanguagesW(m, type, name, resLang, p); return TRUE; }
// One update session for the script and the icon: the file is rewritten once
// and either both land or neither.
static void writeExeResources(const std::string& exe, const std::string& script, const std::string& icoPath) {
    std::string ico; unsigned count = 0;
    auto U = [&](size_t i) { return (unsigned long)(unsigned char)ico[i]; };
    if (!icoPath.empty()) {
        if (!readFileBytes(icoPath, ico)) raiseErr(53, "cannot open icon '" + icoPath + "'");
        if (ico.size() >= 6 && U(0) == 0 && U(1) == 0 && U(2) == 1 && U(3) == 0) count = (unsigned)(U(4) | (U(5) << 8));
        if (count == 0 || ico.size() < 6u + 16u * count) raiseErr(481, "'" + icoPath + "' is not a valid .ico file");
    }
    std::wstring file = utf8ToWide(exe);
    std::vector<ResName> old;                                        // the host's own icons would win over the new one
    if (count) if (HMODULE m = LoadLibraryExW(file.c_str(), nullptr, LOAD_LIBRARY_AS_DATAFILE | LOAD_LIBRARY_AS_IMAGE_RESOURCE)) {
        EnumResourceNamesW(m, (LPCWSTR)RT_GROUP_ICON, resName, (LONG_PTR)&old);
        EnumResourceNamesW(m, (LPCWSTR)RT_ICON, resName, (LONG_PTR)&old);
        FreeLibrary(m);
    }
    HANDLE up = nullptr;
    for (int k = 0; k < 40 && !up; ++k) { up = BeginUpdateResourceW(file.c_str(), FALSE); if (!up) Sleep(50); }       // a virus scanner may be looking at it
    if (!up) raiseErr(70, "cannot write '" + exe + "': " + osError((long)GetLastError()));
    bool ok = UpdateResourceW(up, (LPCWSTR)RT_RCDATA, L"AMBERSCRIPT", 0, (LPVOID)script.data(), (DWORD)script.size()) != 0;
    // The new icon is written over the host's, under the same names and in the
    // same languages: one left in another language would still be shown.
    std::set<WORD> langs;
    bool named = false;
    for (auto& r : old) { langs.insert(r.lang); if (r.type == (LPCWSTR)RT_GROUP_ICON) named = true; }
    if (langs.empty()) langs.insert(0);
    for (auto& r : old) if (r.type == (LPCWSTR)RT_ICON && !(r.isId && r.id >= 1 && r.id <= count)) UpdateResourceW(up, r.type, r.ptr(), r.lang, nullptr, 0);
    // The directory: 14 bytes per entry, holding resource ids instead of offsets.
    std::string grp, bad;
    auto put = [&](unsigned long v, int n) { for (int i = 0; i < n; ++i) grp += (char)((v >> (8 * i)) & 0xFF); };
    put(0, 2); put(1, 2); put(count, 2);
    for (unsigned i = 0; ok && i < count; ++i) {
        size_t e = 6 + 16 * (size_t)i;
        unsigned long bytes = U(e + 8) | (U(e + 9) << 8) | (U(e + 10) << 16) | (U(e + 11) << 24), off = U(e + 12) | (U(e + 13) << 8) | (U(e + 14) << 16) | (U(e + 15) << 24);
        if ((unsigned long long)off + bytes > ico.size()) { ok = false; bad = "'" + icoPath + "' is damaged"; break; }
        grp.append(ico, e, 8); put(bytes, 4); put(i + 1, 2);
        for (WORD lang : langs) ok = ok && UpdateResourceW(up, (LPCWSTR)RT_ICON, MAKEINTRESOURCEW(i + 1), lang, (LPVOID)(ico.data() + off), (DWORD)bytes) != 0;
    }
    auto group = [&](LPCWSTR name, WORD lang) { ok = ok && UpdateResourceW(up, (LPCWSTR)RT_GROUP_ICON, name, lang, (LPVOID)grp.data(), (DWORD)grp.size()) != 0; };
    if (count && !named) group(MAKEINTRESOURCEW(1), *langs.begin());
    if (count) for (auto& r : old) if (r.type == (LPCWSTR)RT_GROUP_ICON) group(r.ptr(), r.lang);
    DWORD err = GetLastError();
    if (!EndUpdateResourceW(up, ok ? FALSE : TRUE) && ok) { ok = false; err = GetLastError(); }
    if (!ok) raiseErr(70, bad.empty() ? "cannot write '" + exe + "': " + osError((long)err) : bad);
}
#else
static bool loadScriptResource(std::string&) { return false; }
#endif
static bool loadEmbeddedScript(std::string& out) {
    if (loadScriptResource(out)) return true;
    std::ifstream f(U8(g_hostExe), std::ios::binary | std::ios::ate);
    long long size = f ? (long long)f.tellg() : 0, tail = (long long)kMagicLen + 8;
    if (size <= tail) return false;
    std::string t((size_t)tail, '\0');
    f.seekg(size - tail); f.read(&t[0], (std::streamsize)tail);
    if (!f || t.compare(8, kMagicLen, kPayloadMagic) != 0) return false;
    unsigned long long n = 0; for (int i = 7; i >= 0; --i) n = (n << 8) | (unsigned char)t[(size_t)i];
    if (n == 0 || n > (unsigned long long)(size - tail)) return false;
    out.assign((size_t)n, '\0');
    f.seekg(size - tail - (long long)n); f.read(&out[0], (std::streamsize)n);
    return !f.fail();
}
static void buildExe(const std::string& scriptPath, const std::string& outPath, bool gui, const std::string& iconPath) {
    std::set<std::string> seen;
    std::string script = spliceIncludes(path::absolute(scriptPath), seen);
    if (script.empty()) raiseErr(5, "the script is empty");
    // --gui picks the host, not which one is running: a right-click entry can use
    // either to build either.
    fs::path h = U8(g_hostExe);
    std::string stem = P8(h.stem()), host = g_hostExe;
    bool runningGui = !stem.empty() && (stem.back() == 'w' || stem.back() == 'W');
    if (gui != runningGui) host = path::join(path::parent(g_hostExe), (gui ? stem + "w" : stem.substr(0, stem.size() - 1)) + P8(h.extension()));
    if (!isFile(host)) raiseErr(53, std::string(gui ? "the windowed" : "the console") + " host was not found next to this one: " + host);
    if (samePath(outPath, scriptPath) || samePath(outPath, host) || samePath(outPath, g_hostExe)) raiseErr(58, "'" + outPath + "' is in use; choose another name for the program");
    std::error_code ec = copyOneFile(host, outPath);
    if (ec) raiseErr(70, "cannot write '" + outPath + "': " + ec.message());
    try {
#ifdef _WIN32
        writeExeResources(outPath, script, iconPath);
#else
        if (!iconPath.empty()) raiseErr(429, "an icon needs the Windows build");
        std::ofstream o(U8(outPath), std::ios::binary | std::ios::app);
        o << script;
        for (int i = 0; i < 8; ++i) o.put((char)(((unsigned long long)script.size() >> (8 * i)) & 0xFF));
        o << kPayloadMagic;
        if (!o) raiseErr(61, "cannot write '" + outPath + "'");
#endif
    } catch (...) { fs::remove(U8(outPath), ec); throw; }            // never leave a half-made program behind
}

// ============================================================================ MAIN
static void setUpStack() {
    char here = 0; const char* volatile base = &here; g_stackBase = base;
    size_t total = 8u << 20;
#ifdef _WIN32
    MEMORY_BASIC_INFORMATION mbi;
    if (VirtualQuery(&here, &mbi, sizeof mbi)) total = (size_t)(&here - (char*)mbi.AllocationBase);
#else
    struct rlimit rl;
    if (getrlimit(RLIMIT_STACK, &rl) == 0) total = rl.rlim_cur == RLIM_INFINITY ? (size_t)64 << 20 : (size_t)rl.rlim_cur;
#endif
    size_t reserve = std::min(total / 4, (size_t)768 << 10);         // for whatever runs at the deepest point
    g_stackRoom = total - reserve;
}
// In the shape of the Windows Script Host message.
static std::string errorReport(const AmberError& e, const Interpreter& in) {
    std::string file = e.file >= 0 && (size_t)e.file < in.files.size() ? in.files[(size_t)e.file] : std::string();
    if (file.empty()) file = in.files[0].empty() ? "(inline script)" : in.files[0];
    if (e.file == 1) file += ", in Execute or Eval";                 // that is where the line and character are
    unsigned long hr = ((unsigned long)e.number & 0xFFFF0000UL) ? (unsigned long)e.number & 0xFFFFFFFFUL : 0x800A0000UL | ((unsigned long)e.number & 0xFFFF);
    char code[16]; std::snprintf(code, sizeof code, "%08lX", hr);
    return "Script:\t" + file + "\nLine:\t" + std::to_string(std::max(e.line, 1L)) + "\nChar:\t" + std::to_string(std::max(e.col, 1L)) +
           "\nError:\t" + e.description + "\nCode:\t" + code + "\nSource:\t" + (e.source.empty() ? "Amber runtime error" : e.source);
}
static void showError(const AmberError& e, Interpreter& in) { if (in.host->interactive) ui::error(errorReport(e, in)); }
static const char kHelp[] =
    "Amber " AMBER_VERSION_TEXT " - a VBScript-compatible scripting language\n"
    "\n"
    "  amber <script.abs> [args...]     run a script file\n"
    "  amber -e \"code\" [args...]        run a piece of code\n"
    "  amber - [args...]                read the script from standard input\n"
    "  amber --check <script.abs>       check the syntax without running it\n"
    "  amber --build <script.abs> [out.exe] [--gui] [--icon file.ico]\n"
    "                                   make a standalone program. Without a name it\n"
    "                                   gets the script's name. Included files are\n"
    "                                   built in. --gui: no console window.\n"
    "  amber --version                  show the version\n"
    "\n"
    "Arguments after the script reach it as Amber.Arguments.";

static int runScript(const std::string& source, const std::string& fullPath, const std::string& dir, const std::vector<std::string>& args) {
    int rc = 0;
    Interpreter in;
#ifdef _WIN32
    g_interp = &in;
#endif
    in.scriptDir = dir;
    in.host->scriptPath = dir; in.host->scriptFullName = fullPath; in.host->scriptArgs = args;
    in.host->scriptName = fullPath.empty() ? std::string() : path::fileName(fullPath);
    auto guarded = [&](const std::function<void()>& f) {
        try { f(); }
        catch (QuitSignal& q) { rc = q.code; }
        catch (AmberError& e) { in.errObj->clear(); if (!e.shown) showError(e, in); rc = 1; }
        catch (const std::bad_alloc&) { ui::error("Amber: out of memory"); rc = 1; }
        catch (const std::exception& e) { ui::error(std::string("Amber internal error: ") + e.what()); rc = 70; }
    };
    guarded([&] { in.run(source, dir, fullPath); });
    disconnectEvents(nullptr);
    guarded([&] { in.shutDown(); });
    if (in.quitPending) rc = in.quitCode;
#ifdef _WIN32
    g_interp = nullptr;
#endif
    return rc;
}
static int runMain(const std::vector<std::string>& argv) {
    setUpStack();
    g_hostExe = hostExePath();
    if (g_hostExe.empty() && !argv.empty()) g_hostExe = argv[0];
    localeApply(0);                                                  // the machine's own, as VBScript does
    auto usage = [](const std::string& m) { ui::error("amber: " + m); return 2; };

    std::string source;
    if (loadEmbeddedScript(source)) {                                // a built program: every argument is the script's
        std::vector<std::string> rest(argv.begin() + (argv.empty() ? 0 : 1), argv.end());
        return runScript(source, g_hostExe, path::parent(g_hostExe), rest);
    }
    size_t i = 1;
    while (i < argv.size() && argv[i].size() > 2 && argv[i][0] == '/' && argv[i][1] == '/') ++i;       // //nologo and friends, from old batch files
    if (i >= argv.size()) return usage("no script given. Try 'amber --help'");
    std::string a = argv[i++];
    auto rest = [&] { return std::vector<std::string>(argv.begin() + (std::ptrdiff_t)std::min(i, argv.size()), argv.end()); };

    if (a == "-h" || a == "--help" || a == "/?")  { ui::echo(kHelp); return 0; }
    if (a == "-v" || a == "--version") { ui::echo("Amber " AMBER_VERSION_TEXT); return 0; }
    if (a == "-e" || a == "--eval") {
        if (i >= argv.size()) return usage(a + " needs some code");
        source = argv[i++];
        return runScript(source, std::string(), P8(fs::current_path()), rest());
    }
    if (a == "-") {
        std::string raw;
        while (stdinRead(raw)) { }
        if (raw.size() >= 3 && raw.compare(0, 3, "\xEF\xBB\xBF") == 0) raw.erase(0, 3);
        return runScript(raw, std::string(), P8(fs::current_path()), rest());
    }
    if (a == "--check" || a == "--build" || a == "-b") {
        std::string src, out, icon; bool gui = false;
        for (; i < argv.size(); ++i) {
            if (argv[i] == "--gui") gui = true;
            else if (argv[i] == "--icon") { if (++i >= argv.size()) return usage("--icon needs a file"); icon = argv[i]; }
            else if (src.empty()) src = argv[i];
            else if (out.empty()) out = argv[i];
            else return usage("unexpected argument '" + argv[i] + "'");
        }
        if (src.empty()) return usage(a + " needs a script");
        std::string full = path::absolute(src), raw;
        if (!readFileBytes(full, raw)) return usage("cannot open file: " + src);
        Interpreter in; in.files[0] = full;
        try { in.checkSyntax(decodeText(raw), path::parent(full)); }
        catch (AmberError& e) { ui::error(errorReport(e, in)); return 1; }
        if (a == "--check") { ui::echo("no errors in " + src); return 0; }
        if (out.empty()) {                                           // a right-click entry can only pass the script
            fs::path o = U8(full);
#ifdef _WIN32
            o.replace_extension(".exe");
#else
            o.replace_extension("");
#endif
            out = P8(o);
        }
        try { buildExe(full, out, gui, icon); }
        catch (AmberError& e) { ui::error("amber: build failed - " + e.description); return 2; }
        ui::echo("built " + out);
        return 0;
    }
    if (a.size() > 1 && a[0] == '-' && !isFile(a)) return usage("unknown option '" + a + "'. Try 'amber --help'");
    std::string full = path::absolute(a), raw;
    if (!isFile(full) || !readFileBytes(full, raw)) return usage("cannot open file: " + a);
    return runScript(decodeText(raw), full, path::parent(full), rest());
}

#ifndef _WIN32
int main(int argc, char** argv) {
    int rc = runMain(std::vector<std::string>(argv, argv + argc));
    return rc;
}
#else
// A crash must not go by unnoticed, least of all in the windowed host.
static LONG WINAPI onCrash(EXCEPTION_POINTERS* x) {
    wchar_t b[160]; DWORD code = x->ExceptionRecord->ExceptionCode;
    wsprintfW(b, L"Amber stopped working (error %08lX). This is a bug in Amber or in a component the script uses.\r\n", (unsigned long)code);
    HANDLE h = GetStdHandle(STD_ERROR_HANDLE); DWORD n;
    if (!g_hasConsole || !h || !WriteConsoleW(h, b, (DWORD)lstrlenW(b), &n, nullptr)) MessageBoxW(nullptr, b, L"Amber", MB_OK | MB_ICONERROR | MB_SETFOREGROUND);
    ExitProcess(70);
}
static int winMain() {
    SetUnhandledExceptionFilter(onCrash);
    CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    RetryFilter* filter = new RetryFilter(); IMessageFilter* before = nullptr;
    CoRegisterMessageFilter(filter, &before);
    int argc = 0; std::vector<std::string> args;                     // the Unicode command line, whatever the host
    if (LPWSTR* w = CommandLineToArgvW(GetCommandLineW(), &argc)) { for (int i = 0; i < argc; ++i) args.push_back(wideToUtf8(w[i])); LocalFree(w); }
    int rc = runMain(args);
    CoRegisterMessageFilter(before, nullptr);
    if (before) before->Release();
    filter->Release();
    CoUninitialize();                                                // the interpreter and its objects are gone by now
    return rc;
}
#ifndef AMBER_GUI
int main() { return winMain(); }
#else
int WINAPI WinMain(HINSTANCE, HINSTANCE, LPSTR, int) {
    // Started from a console: use it. Output that was redirected to a file or a
    // pipe goes there instead. Double-clicked: there is neither, and Echo shows
    // a dialog.
    auto valid = [](DWORD id) { HANDLE h = GetStdHandle(id); return h && h != INVALID_HANDLE_VALUE && GetFileType(h) != FILE_TYPE_UNKNOWN; };
    bool out = valid(STD_OUTPUT_HANDLE), err = valid(STD_ERROR_HANDLE), in = valid(STD_INPUT_HANDLE);
    g_hasConsole = out;
    if (AttachConsole(ATTACH_PARENT_PROCESS)) {
        g_hasConsole = true;
        auto open = [](DWORD id, const wchar_t* name) {
            HANDLE h = CreateFileW(name, GENERIC_READ | GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, 0, nullptr);
            if (h != INVALID_HANDLE_VALUE) SetStdHandle(id, h);
        };
        if (!out) open(STD_OUTPUT_HANDLE, L"CONOUT$");
        if (!err) open(STD_ERROR_HANDLE, L"CONOUT$");
        if (!in)  open(STD_INPUT_HANDLE, L"CONIN$");
    }
    return winMain();
}
#endif
#endif
