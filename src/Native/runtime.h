/* What the C code of a native program needs for numbers, texts, Variants, arrays and errors. All differences between the
   compilers are here. No other headers, no C library and no msvbvm60.dll are used, only functions of Windows. program.h
   has the objects */

typedef signed char vb_s1;
typedef unsigned char vb_u1;
typedef short vb_i2;
typedef unsigned short vb_u2;
typedef int vb_i4;
typedef unsigned int vb_u4;
typedef float vb_r4;
typedef double vb_r8;
#if defined(_MSC_VER) && !defined(__clang__) || defined(__POCC__)
typedef __int64 vb_i8;
typedef unsigned __int64 vb_u8;
#define VB_CALL __stdcall
#define VB_CDECL __cdecl
#define VB_ENTRY __stdcall
#define VB_INLINE static __inline
#define VB_ALIGN __declspec(align(16))
#define VB_NORETURN __declspec(noreturn)
#define VB_RARE __declspec(noinline)
#define VB_TWICE
#pragma warning(disable: 4101 4102 4146 4700 4702)
#else
typedef long long vb_i8;
typedef unsigned long long vb_u8;
#ifdef _WIN64
#define VB_CALL
#define VB_CDECL
#define VB_ENTRY
#else
#define VB_CALL __attribute__((stdcall))
#define VB_CDECL __attribute__((cdecl))
#define VB_ENTRY __attribute__((stdcall))
#endif
#define VB_INLINE static inline
#define VB_ALIGN __attribute__((aligned(16)))
#define VB_NORETURN __attribute__((noreturn))
#define VB_RARE __attribute__((noinline))
#ifdef __TINYC__
#define VB_TWICE
#else
#define VB_TWICE __attribute__((returns_twice))
#endif
#endif
/* an address, as the program sees it in a LongPtr, and the sizes of an address, a slot and a Variant */
#ifdef _WIN64
typedef vb_i8 vb_ptr;
typedef vb_u8 vb_uptr;
#define VB_WORD 8
#define VB_SLOT 32
#define VB_VARIANT 24
#else
typedef vb_i4 vb_ptr;
typedef vb_u4 vb_uptr;
#define VB_WORD 4
#define VB_SLOT 16
#define VB_VARIANT 16
#endif
/* the compiler tells its version, veb build finds this text in the object file. See mdBuild.pvAddCompilerName */
#define VB_TEXT2(x) #x
#define VB_TEXT(x) VB_TEXT2(x)
#if defined(__TINYC__)
#define VB_COMPILER "TinyCC " VB_TEXT(__TINYC__)
#elif defined(__clang__)
#define VB_COMPILER "Clang " VB_TEXT(__clang_major__) "." VB_TEXT(__clang_minor__) "." VB_TEXT(__clang_patchlevel__)
#elif defined(__GNUC__)
#define VB_COMPILER "GCC " VB_TEXT(__GNUC__) "." VB_TEXT(__GNUC_MINOR__) "." VB_TEXT(__GNUC_PATCHLEVEL__)
#elif defined(__POCC__)
#define VB_COMPILER "Pelles C " VB_TEXT(__POCC__)
#else
#define VB_COMPILER "Visual C++ " VB_TEXT(_MSC_FULL_VER)
#endif
#ifndef VB_PART
extern const char vb_compiler[];
const char vb_compiler[] = "@compiler:" VB_COMPILER;
#endif
/* a large program is compiled in several files, see mdBuild.pvSaveParts. VB_PARTS is for the one with the variables and the
   tables, VB_PART for the others, which have only procedures. VB_SHARE is a variable, VB_CODE a function of all files */
#if defined(VB_PART)
#define VB_SHARE extern
#define VB_CODE
#define VB_KNOWN(x) extern x;
#elif defined(VB_PARTS)
#define VB_SHARE
#define VB_CODE
#define VB_KNOWN(x) extern x;
#else
#define VB_SHARE static
#define VB_CODE static
#define VB_KNOWN(x) static x;
#endif
#define VB_NEXT -1
#define VB_ERR_OVERFLOW 6
#define VB_ERR_SUBSCRIPT 9
#define VB_ERR_ZERO 11
#define VB_ERR_CALL 5
#define VB_ERR_SPACE 14
#define VB_ERR_RESUME 20
#define VB_ERR_STACK 28
#define VB_ERR_NOTHING 91

/* memory */
#define U1(a) (*(vb_u1 *)(a))
#define I2(a) (*(vb_i2 *)(a))
#define I4(a) (*(vb_i4 *)(a))
#define I8(a) (*(vb_i8 *)(a))
#define R4(a) (*(vb_r4 *)(a))
#define R8(a) (*(vb_r8 *)(a))
#define P(a) (*(vb_ptr *)(a))
/* the descriptor of an array. Its dimensions start with the last one */
#define A_DIMS(v) VT(v)
#define A_FLAGS(v) VT((v) + 2)
#define A_SIZE(v) I4((v) + 4)
#define A_LOCKS(v) I4((v) + 8)
#define A_DATA(v) P((v) + 8 + VB_WORD)
#define A_COUNT(v, i) I4((v) + 8 + 2 * VB_WORD + 8 * (i))
#define A_FIRST(v, i) I4((v) + 12 + 2 * VB_WORD + 8 * (i))

#define VB_ERR_MEMORY 7
#define VB_ERR_LOCKED 10
#define VB_ERR_TYPE 13
#define VB_ERR_LOOP 92
#define VB_ERR_PATTERN 93
#define VB_ERR_NULL 94
#define VB_ERR_CREATE 429
#define VB_ERR_MEMBER 438
#define VB_ERR_OBJECT 424
#define VB_MAX_ERROR 65535
#define VB_LOCALE 0x400
#define VB_FIRST_TYPE 64

#define T_BOOL 0
#define T_BYTE 1
#define T_INT 2
#define T_LONG 3
#define T_PTR 4
#define T_SNG 5
#define T_DBL 6
#define T_CUR 7
#define T_DATE 8
#define T_STR 9
#define T_OBJ 10
#define T_VAR 11
#define T_REC 12
#define T_ARR 13

/* a type of the program. The list has the type and the offset of each field of a UDT, or the bounds of an array. The
   names are those of the UDT and of its fields, only for a program that puts a UDT in a Variant */
#define K_RECORD 1
#define K_TEXT 2
#define K_ARRAY 3
#define K_FIXED 4
#define K_OBJECT 5
#define K_SINK 6
typedef struct {
    vb_i4 kind;
    vb_i4 size;
    vb_i4 owned;
    vb_i4 element;
    vb_i4 count;
    const vb_i4 *list;
    const vb_ptr *names;
} vb_type;
VB_SHARE const vb_type *vb_types;
#define TYPE(t) (vb_types[(t) - VB_FIRST_TYPE])
#define KIND(t) ((t) < VB_FIRST_TYPE ? 0 : TYPE(t).kind)

/* functions of Windows. They are found at the start, so the file imports only two of them */
#define VB_IMPORTS(X, Y) \
    X(kernel32, vb_ptr, GetProcessHeap, (void)) \
    X(kernel32, vb_ptr, HeapAlloc, (vb_ptr, vb_u4, vb_uptr)) \
    X(kernel32, vb_i4, HeapFree, (vb_ptr, vb_u4, vb_ptr)) \
    X(kernel32, vb_ptr, VirtualAlloc, (vb_ptr, vb_uptr, vb_u4, vb_u4)) \
    X(kernel32, vb_uptr, VirtualQuery, (vb_ptr, vb_ptr, vb_uptr)) \
    X(kernel32, vb_i4, GetLastError, (void)) \
    X(kernel32, vb_i4, GetCurrentThreadId, (void)) \
    X(kernel32, vb_i4, GetCurrentProcessId, (void)) \
    X(kernel32, void, SetLastError, (vb_i4)) \
    X(kernel32, vb_ptr, GetModuleHandleW, (vb_ptr)) \
    X(kernel32, vb_i4, GetModuleFileNameW, (vb_ptr, vb_ptr, vb_u4)) \
    X(kernel32, vb_i4, CompareStringW, (vb_u4, vb_u4, vb_ptr, vb_i4, vb_ptr, vb_i4)) \
    X(kernel32, vb_i4, LCMapStringW, (vb_u4, vb_u4, vb_ptr, vb_i4, vb_ptr, vb_i4)) \
    X(kernel32, void, ExitProcess, (vb_u4)) \
    X(kernel32, void, RtlUnwind, (vb_ptr, vb_ptr, vb_ptr, vb_ptr)) \
    X(kernel32, vb_i4, MultiByteToWideChar, (vb_u4, vb_u4, vb_ptr, vb_i4, vb_ptr, vb_i4)) \
    X(kernel32, vb_i4, WideCharToMultiByte, (vb_u4, vb_u4, vb_ptr, vb_i4, vb_ptr, vb_i4, vb_ptr, vb_ptr)) \
    X(ole32, vb_i4, OleInitialize, (vb_ptr)) \
    X(ole32, vb_i4, CoCreateInstance, (vb_ptr, vb_ptr, vb_u4, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_ptr, SysAllocStringByteLen, (vb_ptr, vb_u4)) \
    X(oleaut32, void, SysFreeString, (vb_ptr)) \
    X(oleaut32, vb_i4, SysReAllocStringLen, (vb_ptr, vb_ptr, vb_u4)) \
    X(oleaut32, vb_i4, VariantClear, (vb_ptr)) \
    X(oleaut32, vb_i4, VariantCopy, (vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VariantCopyInd, (vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VariantChangeTypeEx, (vb_ptr, vb_ptr, vb_u4, vb_i4, vb_i4)) \
    X(oleaut32, vb_i4, VarCyMul, (vb_i8, vb_i8, vb_ptr)) \
    X(oleaut32, vb_i4, VarAdd, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarSub, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarMul, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarDiv, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarIdiv, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarMod, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarPow, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarAnd, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarOr, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarXor, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarEqv, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarImp, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarCat, (vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarCmp, (vb_ptr, vb_ptr, vb_u4, vb_u4)) \
    X(oleaut32, vb_i4, VarNeg, (vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, VarNot, (vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, DispCallFunc, (vb_ptr, vb_uptr, vb_i4, vb_i4, vb_u4, vb_ptr, vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, LoadTypeLibEx, (vb_ptr, vb_i4, vb_ptr)) \
    X(oleaut32, vb_i4, GetErrorInfo, (vb_u4, vb_ptr)) \
    X(oleaut32, vb_i4, SetErrorInfo, (vb_u4, vb_ptr)) \
    X(oleaut32, vb_i4, CreateErrorInfo, (vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayAllocData, (vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayAllocDescriptor, (vb_u4, vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayAllocDescriptorEx, (vb_i4, vb_u4, vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayCopy, (vb_ptr, vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayDestroy, (vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayDestroyDescriptor, (vb_ptr)) \
    X(oleaut32, vb_i4, SafeArrayRedim, (vb_ptr, vb_ptr)) \
    Y(msvcrt, vb_r8, pow, (vb_r8, vb_r8))
#define VB_DECLARE(dll, type, name, params) VB_SHARE type (VB_CALL *f_##name)params;
#define VB_DECLARE_C(dll, type, name, params) VB_SHARE type (VB_CDECL *f_##name)params;
VB_IMPORTS(VB_DECLARE, VB_DECLARE_C)

vb_ptr VB_CALL LoadLibraryA(const char *name);
vb_ptr VB_CALL GetProcAddress(vb_ptr library, const char *name);

/* what each thread of a DLL has for itself, when its classes can be used in several apartments. After it come the module
   variables of the program. An EXE without threads has it only once */
typedef struct {
    /* the current error. The runtime has its texts */
    struct {
        vb_i4 number;
        vb_ptr source;
        vb_ptr description;
        vb_ptr help_file;
        vb_i4 help_context;
        vb_i4 raised;
        vb_i4 line;
    } error;
    vb_i4 dll_error;
    /* where the last error was, and where the program has called the library the last time */
    vb_i4 fault;
    vb_i4 site;
    struct vb_frame *frames;
    /* the end of the stack */
    vb_ptr limit;
    vb_i4 thread;
    /* events */
    void *connections;
    vb_i4 connection_count;
    vb_i4 connection_size;
    vb_i4 serial;
    /* the members of objects from outside, for IDispatch */
    vb_i4 external_ids[256];
    vb_i4 external_count;
    /* 0 before Main, 1 when it has failed, 2 after it */
    vb_i4 state;
    /* a bit for each project whose Main has run on this thread */
    vb_i4 projects[8];
} vb_local;
#define VB_LOCAL_HEAD ((sizeof(vb_local) + 15) & ~15)

#ifdef VB_APARTMENT
/* read from the block that Windows has for the thread, because TlsGetValue changes the last error */
vb_i4 VB_CALL TlsAlloc(void);
vb_i4 VB_CALL TlsFree(vb_i4 index);
vb_i4 VB_CALL TlsSetValue(vb_i4 index, vb_ptr value);
VB_SHARE vb_i4 vb_tls;
#ifdef _WIN64
#define VB_TLS_FIRST 0x1480
#define VB_TLS_OTHER 0x1780
#else
#define VB_TLS_FIRST 0xE10
#define VB_TLS_OTHER 0xF94
#endif
#if defined(_MSC_VER) && !defined(__clang__)
#ifdef _WIN64
unsigned __int64 __readgsqword(unsigned long offset);
#pragma intrinsic(__readgsqword)
#define VB_READ_BLOCK(offset) (vb_ptr)__readgsqword(offset)
#else
unsigned long __readfsdword(unsigned long offset);
#pragma intrinsic(__readfsdword)
#define VB_READ_BLOCK(offset) (vb_ptr)__readfsdword(offset)
#endif
#else
VB_INLINE vb_ptr own_read_block(vb_ptr offset)
{
    vb_ptr r;
#ifdef _WIN64
    __asm__ volatile("movq %%gs:(%1), %0" : "=r"(r) : "r"(offset));
#else
    __asm__ volatile("movl %%fs:(%1), %0" : "=r"(r) : "r"(offset));
#endif
    return r;
}
#define VB_READ_BLOCK(offset) own_read_block(offset)
#endif
static vb_ptr own_find_local(void)
{
    vb_ptr other = VB_READ_BLOCK(VB_TLS_OTHER);
    return other == 0 ? 0 : P(other + (vb_tls - 64) * VB_WORD);
}
VB_INLINE vb_ptr own_get_local(void)
{
    vb_i4 i = vb_tls;
    return i < 64 ? VB_READ_BLOCK(VB_TLS_FIRST + i * VB_WORD) : own_find_local();
}
#define LOCAL(name) (((vb_local *)own_get_local())->name)
#else
VB_SHARE vb_local vb_only;
#define LOCAL(name) (vb_only.name)
#endif
#define vb_err LOCAL(error)
#define vb_dll_error LOCAL(dll_error)
#define vb_fault LOCAL(fault)
#define vb_site LOCAL(site)
#define vb_frames LOCAL(frames)
#define vb_limit LOCAL(limit)
#define vb_thread LOCAL(thread)

/* the function of a Declare, whose name can be a number, #410. An error that is not 0 is returned with the name still unknown */
static vb_i4 own_find(vb_ptr *f, const char *library, const char *name)
{
    vb_ptr h = LoadLibraryA(library);
    vb_i4 n = 0;
    if (h == 0) return 48;
    if (name[0] == '#') {
        while (*++name != 0) n = n * 10 + *name - '0';
        name = (const char *)(vb_ptr)n;
    }
    *f = GetProcAddress(h, name);
    return *f == 0 ? 453 : 0;
}

/* set CL=/DVB_TRACE writes the line of each error in the C code, from the inner function to the outer ones */
#ifdef VB_TRACE
static void own_trace(vb_i4 line, vb_i4 e)
{
    vb_ptr h = LoadLibraryA("kernel32"), out;
    char s[24];
    vb_i4 i = 24, n = e;
    s[--i] = '\n';
    do { s[--i] = (char)('0' + (vb_u4)n % 10); n = (vb_u4)n / 10; } while (n != 0);
    s[--i] = ' ';
    do { s[--i] = (char)('0' + line % 10); line /= 10; } while (line != 0);
    out = ((vb_ptr (VB_CALL *)(vb_i4))GetProcAddress(h, "GetStdHandle"))(-12);
    ((vb_i4 (VB_CALL *)(vb_ptr, vb_ptr, vb_i4, vb_ptr, vb_ptr))GetProcAddress(h, "WriteFile"))(out, (vb_ptr)s + i, 24 - i, (vb_ptr)&n, 0);
}
#define FAIL(n, code) { p = n; e = code; own_trace(__LINE__, e); goto fail; }
#define CHECK(n, call) { if ((e = (call)) != 0) { p = n; own_trace(__LINE__, e); goto fail; } }
#else
#define FAIL(n, code) { p = n; e = code; goto fail; }
#define CHECK(n, call) { if ((e = (call)) != 0) { p = n; goto fail; } }
#endif

/* memory, filled with zeros */
VB_SHARE vb_ptr own_heap;
#define NEW(size) f_HeapAlloc(own_heap, 8, size)
#define FREE(p) f_HeapFree(own_heap, 0, p)

static void own_zero(vb_ptr p, vb_i4 n)
{
    for (; n > 3; n -= 4, p += 4) I4(p) = 0;
    for (; n > 0; n--, p++) U1(p) = 0;
}

/* errors. A procedure that owns values or handles errors is in a list while it runs. An error goes through this list and
   releases what each one owns, without going back into it, and continues in the first one that handles it. The plan of a
   procedure has pairs of a type and a place for its variables, with 0x10000 for a UDT that has memory of its own, and for some positions a letter for each value that an
   expression still has there. Places start at the end of the frame */
typedef struct {
    vb_i4 position;
    const char *kinds;
} vb_state;

typedef struct {
    vb_i4 size;
    vb_i4 first;
    const vb_i4 *values;
    const vb_state *states;
    vb_i4 handles;
} vb_plan;

typedef struct vb_frame {
    struct vb_frame *previous;
    const vb_plan *plan;
    vb_ptr position;
} vb_frame;

/* target is where errors continue, 0 for nowhere. At is the statement that Resume needs, while an error is handled */
typedef struct {
    vb_frame f;
    vb_i4 target;
    vb_i4 handled;
    vb_i4 at;
    vb_i4 line;
    vb_i4 error;
    vb_i4 filler;
    vb_ptr registers[VB_WORD == 8 ? 14 : 6];
} vb_handler;

/* own_enter keeps the registers and returns 0. After own_jump it returns again, now with 1 */
#if !defined(_MSC_VER) || defined(__clang__)
vb_i4 own_enter(vb_ptr *registers) VB_TWICE;
VB_NORETURN void own_jump(vb_ptr *registers);
#ifdef VB_PART
#elif defined(_WIN64)
__asm__(".globl own_enter\nown_enter:\nmov %rbx,(%rcx)\nmov %rbp,8(%rcx)\nmov %rdi,16(%rcx)\nmov %rsi,24(%rcx)\nmov %r12,32(%rcx)\nmov %r13,40(%rcx)\nmov %r14,48(%rcx)\nmov %r15,56(%rcx)\n"
    "lea 8(%rsp),%rax\nmov %rax,64(%rcx)\nmov (%rsp),%rax\nmov %rax,72(%rcx)\nmovups %xmm6,80(%rcx)\nmovups %xmm7,96(%rcx)\nxor %eax,%eax\nret\n"
    ".globl own_jump\nown_jump:\nmov (%rcx),%rbx\nmov 8(%rcx),%rbp\nmov 16(%rcx),%rdi\nmov 24(%rcx),%rsi\nmov 32(%rcx),%r12\nmov 40(%rcx),%r13\nmov 48(%rcx),%r14\nmov 56(%rcx),%r15\n"
    "movups 80(%rcx),%xmm6\nmovups 96(%rcx),%xmm7\nmov 64(%rcx),%rsp\nmov $1,%eax\nmov 72(%rcx),%rcx\njmp *%rcx\n");
#else
#ifdef __TINYC__
#define VB_NAME(x) x
#else
#define VB_NAME(x) "_" x
#endif
__asm__(".globl " VB_NAME("own_enter") "\n" VB_NAME("own_enter") ":\nmov 4(%esp),%eax\nmov %ebx,(%eax)\nmov %esi,4(%eax)\nmov %edi,8(%eax)\nmov %ebp,12(%eax)\nlea 4(%esp),%ecx\nmov %ecx,16(%eax)\n"
    "mov (%esp),%ecx\nmov %ecx,20(%eax)\nxor %eax,%eax\nret\n"
    ".globl " VB_NAME("own_jump") "\n" VB_NAME("own_jump") ":\nmov 4(%esp),%edx\nmov (%edx),%ebx\nmov 4(%edx),%esi\nmov 8(%edx),%edi\nmov 12(%edx),%ebp\nmov 16(%edx),%esp\nmov $1,%eax\nmov 20(%edx),%ecx\njmp *%ecx\n");
#endif
#elif !defined(_WIN64)
/* this compiler looks which registers a function changes and keeps values in the others, but after own_jump they have
   something else. It cannot look behind a pointer */
__declspec(naked) static vb_i4 __cdecl own_enter_code(vb_ptr *registers)
{
    __asm {
        mov eax, [esp + 4]
        mov [eax], ebx
        mov [eax + 4], esi
        mov [eax + 8], edi
        mov [eax + 12], ebp
        lea ecx, [esp + 4]
        mov [eax + 16], ecx
        mov ecx, [esp]
        mov [eax + 20], ecx
        xor eax, eax
        ret
    }
}
static vb_i4 (__cdecl *volatile own_enter)(vb_ptr *registers) = own_enter_code;
__declspec(naked) VB_NORETURN static void __cdecl own_jump(vb_ptr *registers)
{
    __asm {
        mov edx, [esp + 4]
        mov ebx, [edx]
        mov esi, [edx + 4]
        mov edi, [edx + 8]
        mov ebp, [edx + 12]
        mov esp, [edx + 16]
        mov eax, 1
        jmp dword ptr [edx + 20]
    }
}
#else
/* the same instructions as above. This compiler has no other way to say them */
#pragma section(".text")
__declspec(allocate(".text")) static const vb_u1 own_enter_code[] = {
    0x48, 0x89, 0x19, 0x48, 0x89, 0x69, 8, 0x48, 0x89, 0x79, 16, 0x48, 0x89, 0x71, 24, 0x4C, 0x89, 0x61, 32, 0x4C, 0x89, 0x69, 40, 0x4C, 0x89, 0x71, 48, 0x4C, 0x89, 0x79, 56,
    0x48, 0x8D, 0x44, 0x24, 8, 0x48, 0x89, 0x41, 64, 0x48, 0x8B, 0x04, 0x24, 0x48, 0x89, 0x41, 72, 0x0F, 0x11, 0x71, 80, 0x0F, 0x11, 0x79, 96, 0x31, 0xC0, 0xC3};
__declspec(allocate(".text")) static const vb_u1 own_jump_code[] = {
    0x48, 0x8B, 0x19, 0x48, 0x8B, 0x69, 8, 0x48, 0x8B, 0x79, 16, 0x48, 0x8B, 0x71, 24, 0x4C, 0x8B, 0x61, 32, 0x4C, 0x8B, 0x69, 40, 0x4C, 0x8B, 0x71, 48, 0x4C, 0x8B, 0x79, 56,
    0x0F, 0x10, 0x71, 80, 0x0F, 0x10, 0x79, 96, 0x48, 0x8B, 0x61, 64, 0xB8, 1, 0, 0, 0, 0xFF, 0x61, 72};
#define own_enter ((vb_i4 (*)(vb_ptr *))own_enter_code)
#define own_jump ((void (*)(vb_ptr *))own_jump_code)
#endif

/* code that others call, or that has to go on after an error. It is the last one that an error reaches */
static const vb_plan own_catch_plan = {0, 0, 0, 0, 1};
#define VB_CATCH(c) { c.f.previous = vb_frames; c.f.plan = &own_catch_plan; c.f.position = 0; c.target = 1; c.handled = 0; vb_frames = &c.f; }
#define VB_LEAVE(c) vb_frames = c.f.previous;
#define VB_ENTER(x, q) { x.previous = vb_frames; x.plan = &q; x.position = 0; vb_frames = &x; }
VB_NORETURN static void own_raise(vb_i4 position, vb_i4 e);

/* p stays in a register when nothing needs its address */
#if (defined(__clang__) || defined(__GNUC__)) && !defined(__TINYC__)
#ifdef _WIN64
register vb_uptr vb_stack __asm__("rsp");
#else
register vb_uptr vb_stack __asm__("esp");
#endif
#define VB_CHECK_STACK(n) if (vb_stack < (vb_uptr)vb_limit) own_raise(n, VB_ERR_STACK);
#elif defined(_MSC_VER)
#define VB_CHECK_STACK(n) { vb_i4 vb_place; if ((vb_uptr)&vb_place < (vb_uptr)vb_limit) own_raise(n, VB_ERR_STACK); }
#else
#define VB_CHECK_STACK(n) if ((vb_uptr)&p < (vb_uptr)vb_limit) own_raise(n, VB_ERR_STACK);
#endif

#define VB_FINITE(x) ((x) - (x) == 0)

#if defined(_MSC_VER) && !defined(__clang__)
__int64 __emul(int, int);
#pragma intrinsic(__emul)
#define VB_MUL(x, y) __emul(x, y)
#else
#define VB_MUL(x, y) ((vb_i8)(x) * (y))
#endif

/* functions of the program that shift or rotate, see mdShift.bas. The count is not larger than the number of bits */
#if defined(_MSC_VER) && !defined(__clang__)
unsigned int __cdecl _rotl(unsigned int, int);
unsigned int __cdecl _rotr(unsigned int, int);
unsigned __int64 __cdecl _rotl64(unsigned __int64, int);
unsigned __int64 __cdecl _rotr64(unsigned __int64, int);
unsigned long __cdecl _byteswap_ulong(unsigned long);
unsigned __int64 __cdecl _byteswap_uint64(unsigned __int64);
#pragma intrinsic(_rotl, _rotr, _rotl64, _rotr64, _byteswap_ulong, _byteswap_uint64)
#define VB_ROTL32(x, n) ((vb_i4)_rotl((vb_u4)(x), n))
#define VB_ROTR32(x, n) ((vb_i4)_rotr((vb_u4)(x), n))
#define VB_ROTL64(x, n) ((vb_i8)_rotl64((vb_u8)(x), n))
#define VB_ROTR64(x, n) ((vb_i8)_rotr64((vb_u8)(x), n))
#define VB_SWAP32(x, n) ((vb_i4)_byteswap_ulong((vb_u4)(x)))
#define VB_SWAP64(x, n) ((vb_i8)_byteswap_uint64((vb_u8)(x)))
#else
#define VB_ROTL32(x, n) ((vb_i4)((vb_u4)(x) << ((n) & 31) | (vb_u4)(x) >> (-(n) & 31)))
#define VB_ROTR32(x, n) ((vb_i4)((vb_u4)(x) >> ((n) & 31) | (vb_u4)(x) << (-(n) & 31)))
#define VB_ROTL64(x, n) ((vb_i8)((vb_u8)(x) << ((n) & 63) | (vb_u8)(x) >> (-(n) & 63)))
#define VB_ROTR64(x, n) ((vb_i8)((vb_u8)(x) >> ((n) & 63) | (vb_u8)(x) << (-(n) & 63)))
#if (defined(__clang__) || defined(__GNUC__)) && !defined(__TINYC__)
#define VB_SWAP32(x, n) ((vb_i4)__builtin_bswap32((vb_u4)(x)))
#define VB_SWAP64(x, n) ((vb_i8)__builtin_bswap64((vb_u8)(x)))
#else
#define VB_SWAP32(x, n) own_swap_4(x)
#define VB_SWAP64(x, n) ((vb_i8)((vb_u8)(vb_u4)own_swap_4((vb_i4)(x)) << 32 | (vb_u4)own_swap_4((vb_i4)((vb_u8)(x) >> 32))))
VB_INLINE vb_i4 own_swap_4(vb_i4 x)
{
    vb_u4 v = (vb_u4)x;

    return (vb_i4)(v << 24 | (v & 0xFF00) << 8 | (v >> 8 & 0xFF00) | v >> 24);
}
#endif
#endif
#define VB_SHL32(x, n) ((vb_i4)((vb_u4)(x) << (n)))
#define VB_SHR32(x, n) ((vb_i4)((vb_u4)(x) >> (n)))
#define VB_SAR32(x, n) ((vb_i4)(x) >> (n))
#define VB_SHL64(x, n) ((vb_i8)((vb_u8)(x) << (n)))
#define VB_SHR64(x, n) ((vb_i8)((vb_u8)(x) >> (n)))
#define VB_SAR64(x, n) ((vb_i8)(x) >> (n))

/* 1 when the numbers are the sign bit (kind 1), powers of two (2) or masks (3). Any store to them makes the state 0 */
static vb_i4 own_check_table(vb_i4 *state, vb_ptr v, vb_i4 kind, vb_i4 count, vb_i4 size)
{
    vb_i8 x, y;
    vb_i4 i;

    if (*state == 0) {
        *state = 1;
        for (i = 0; i < count; i++) {
            x = (vb_i8)((vb_u8)1 << (kind == 1 ? 8 * size - 1 : i));
            if (kind == 3) x = (vb_i8)((vb_u8)x * 2 - 1);
            y = size == 8 ? I8(v + 8 * i) : I4(v + 4 * i);
            if (size == 4) x = (vb_i4)x;
            if (x != y) *state = 2;
        }
    }
    return *state == 1;
}

/* veb build --unchecked: a Long wraps around, and indexes of arrays are not checked */
#ifdef VB_UNCHECKED
#define VB_OUTSIDE(x) 0
#define ADD_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) + (vb_u4)(y));
#define SUB_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) - (vb_u4)(y));
#define MUL_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) * (vb_u4)(y));
#define IDIV_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? (vb_i4)(0 - (vb_u4)v) : v / w; }
#define NEG_I4(r, x, n) r = (vb_i4)(0 - (vb_u4)(x));
#define NARROW_I4(r, x, n) r = (vb_i4)(x);
#define NARROW_I2(r, x, n) r = (vb_i2)(x);
#define NARROW_U1(r, x, n) r = (vb_u1)(x);
#define ADD_PTR(r, x, y, n) r = (vb_i8)((vb_u8)(x) + (vb_u8)(y));
#define SUB_PTR(r, x, y, n) r = (vb_i8)((vb_u8)(x) - (vb_u8)(y));
#define MUL_PTR(r, x, y, n) r = (vb_i8)((vb_u8)(x) * (vb_u8)(y));
#define IDIV_PTR(r, x, y, n) { vb_i8 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? (vb_i8)(0 - (vb_u8)v) : v / w; }
#else
#define VB_OUTSIDE(x) (x)
#define IDIV_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) if (w == -1 && v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = v / w; }
#define NEG_I4(r, x, n) { vb_i4 v = x; if (v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = -v; }
#define NARROW_I4(r, x, n) { vb_i8 q = x; if (q != (vb_i4)q) FAIL(n, VB_ERR_OVERFLOW) r = (vb_i4)q; }
#define NARROW_I2(r, x, n) { vb_i4 z = x; if (z != (vb_i2)z) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define NARROW_U1(r, x, n) { vb_i4 z = x; if (z != (vb_u1)z) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define ADD_PTR(r, x, y, n) ADD_I8(r, x, y, n)
#define SUB_PTR(r, x, y, n) SUB_I8(r, x, y, n)
#define MUL_PTR(r, x, y, n) { vb_i8 z; if (vb_multiply(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define IDIV_PTR(r, x, y, n) { vb_i8 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) if (w == -1) SUB_I8(r, 0, v, n) else r = v / w; }
#if defined(__GNUC__) && __GNUC__ >= 5 || defined(__clang__)
#define ADD_I4(r, x, y, n) { vb_i4 z; if (__builtin_sadd_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I4(r, x, y, n) { vb_i4 z; if (__builtin_ssub_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I4(r, x, y, n) { vb_i4 z; if (__builtin_smul_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#else
#define ADD_I4(r, x, y, n) { vb_i4 v = x, w = y, z = (vb_i4)((vb_u4)v + (vb_u4)w); if (((v ^ z) & (w ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I4(r, x, y, n) { vb_i4 v = x, w = y, z = (vb_i4)((vb_u4)v - (vb_u4)w); if (((v ^ w) & (v ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I4(r, x, y, n) { vb_i8 z = VB_MUL(x, y); if (z != (vb_i4)z) FAIL(n, VB_ERR_OVERFLOW) r = (vb_i4)z; }
#endif
#endif
#define MOD_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? 0 : v % w; }

/* a LongLong, or a LongPtr of x64. A product of two numbers with 32 bits always fits */
#define MOD_PTR(r, x, y, n) { vb_i8 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? 0 : v % w; }
VB_INLINE vb_i4 vb_multiply(vb_i8 x, vb_i8 y, vb_i8 *z)
{
    *z = (vb_i8)((vb_u8)x * (vb_u8)y);
    if (x == (vb_i4)x && y == (vb_i4)y || x == 0) return 0;
    return x == -1 ? *z == y && y != 0 : *z / x != y;
}

/* the results of smaller types fit in a Long */
#define DIV_SMALL(r, x, y, n) { vb_i4 w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = (x) / w; }
#define MOD_SMALL(r, x, y, n) { vb_i4 w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = (x) % w; }

/* a result that is not finite is an error */
#define CALC_R8(r, x, op, y, code, n) { vb_r8 v = x, w = y, z = v op w; if (!VB_FINITE(z)) CHECK(n, vb_calculate_r8(code, v, w, &z)) r = z; }
#define CALC_R4(r, x, op, y, code, n) { vb_r8 z = (vb_r8)(x) op (vb_r8)(y); if (!(z < 3.4028235677973299E+38 && z > -3.4028235677973299E+38)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_r4)z; }
#define POW_R8(r, x, y, code, n) { vb_r8 z; CHECK(n, vb_calculate_r8(code, x, y, &z)) r = z; }
#define DIV_R4(r, x, y, n) { vb_r4 v = x, w = y; if (w == 0) FAIL(n, v == 0 ? VB_ERR_OVERFLOW : VB_ERR_ZERO) CALC_R4(r, v, /, w, 0, n) }
#define ADD_I8(r, x, y, n) { vb_i8 v = x, w = y, z = (vb_i8)((vb_u8)v + (vb_u8)w); if (((v ^ z) & (w ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I8(r, x, y, n) { vb_i8 v = x, w = y, z = (vb_i8)((vb_u8)v - (vb_u8)w); if (((v ^ w) & (v ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I8(r, x, y, n) { vb_i8 z; CHECK(n, own_error(f_VarCyMul(x, y, (vb_ptr)&z))) r = z; }

/* from Single and Double, halves go to the even number */
#define ROUND_I4(r, x, from, to, n) { vb_r8 v = x; if (!(v >= from && v < to)) FAIL(n, VB_ERR_OVERFLOW) r = vb_round(v); }
#define ROUND_I8(r, x, n) { vb_r8 v = x; if (!(v >= -9223372036854775808.0 && v < 9223372036854775808.0)) FAIL(n, VB_ERR_OVERFLOW) r = vb_round_wide(v); }
#define NARROW_R4(r, x, n) { vb_r8 v = x; if (!(v < 3.4028235677973299E+38 && v > -3.4028235677973299E+38)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_r4)v; }
/* other conversions between numbers */
#define CONVERT(r, x, from, to, n, put, get) { vb_ptr z[4]; put(z) = x; CHECK(n, x_conv((vb_ptr)z, from, to)) r = get(z); }

static vb_i4 own_error(vb_i4 h);
static vb_i4 own_calculate(vb_i4 code, vb_r8 *x, vb_r8 y);
static vb_i4 x_conv(vb_ptr a, vb_i4 from, vb_i4 to);
static void own_release(vb_i4 t, vb_ptr a);
static void own_add_reference(vb_ptr o);
static void own_release_reference(vb_ptr o);
VB_INLINE vb_i4 vb_calculate_r8(vb_i4 code, vb_r8 left, vb_r8 right, vb_r8 *result)
{
    *result = left;
    return own_calculate(code, result, right);
}

/* the lowest bits of the sum are the whole number */
VB_INLINE vb_i4 vb_round(vb_r8 x)
{
    volatile vb_r8 z = x + 6755399441055744.0;
    return *(vb_i4 *)&z;
}

/* between numbers of 64 bits and a Double, halves go to the even number. For x86 the compilers would need their libraries */
#ifdef _WIN64
VB_INLINE vb_i8 vb_round_wide(vb_r8 x)
{
    vb_i8 z = (vb_i8)x;
    vb_r8 rest = x - (vb_r8)z;
    if (rest > 0.5 || (rest == 0.5 && (z & 1))) return z + 1;
    if (rest < -0.5 || (rest == -0.5 && (z & 1))) return z - 1;
    return z;
}
VB_INLINE vb_r8 vb_wide_r8(vb_i8 x) { return (vb_r8)x; }
#elif defined(_MSC_VER) && !defined(__clang__) || defined(__POCC__)
VB_INLINE vb_i8 vb_round_wide(vb_r8 x) { vb_i8 z; __asm { fld qword ptr x } __asm { fistp qword ptr z } return z; }
VB_INLINE vb_r8 vb_wide_r8(vb_i8 x) { vb_r8 z; __asm { fild qword ptr x } __asm { fstp qword ptr z } return z; }
#else
VB_INLINE vb_i8 vb_round_wide(vb_r8 x) { vb_i8 z; __asm__ __volatile__("fldl %1\n\tfistpll %0" : "=m"(z) : "m"(x)); return z; }
VB_INLINE vb_r8 vb_wide_r8(vb_i8 x) { vb_r8 z; __asm__ __volatile__("fildll %1\n\tfstpl %0" : "=m"(z) : "m"(x)); return z; }
#endif
#if defined(__TINYC__) && !defined(_WIN64) && !defined(VB_PART)
/* TCC calls these for numbers of 64 bits */
static vb_u8 own_divide_wide(vb_u8 x, vb_u8 y, vb_u8 *rest)
{
    union { vb_u8 w; vb_u4 h[2]; } n, d, q, r, t;
    n.w = x;
    d.w = y;
    q.w = 0;
    r.w = 0;
    if (d.h[1] == 0) {
        q.h[1] = n.h[1] / d.h[0];
        r.h[0] = n.h[1] % d.h[0];
        __asm__("divl %4" : "=a"(q.h[0]), "=d"(r.h[0]) : "0"(n.h[0]), "1"(r.h[0]), "r"(d.h[0]));
    } else {
        vb_i4 i;
        /* the quotient has at most 32 bits */
        r.h[0] = n.h[1];
        for (i = 31; i >= 0; i--) {
            vb_u4 over = r.h[1] >> 31;
            r.h[1] = r.h[1] << 1 | r.h[0] >> 31;
            r.h[0] = r.h[0] << 1 | (n.h[0] >> i & 1);
            if (over || r.h[1] > d.h[1] || (r.h[1] == d.h[1] && r.h[0] >= d.h[0])) {
                t.h[0] = r.h[0] - d.h[0];
                t.h[1] = r.h[1] - d.h[1] - (r.h[0] < d.h[0]);
                r.w = t.w;
                q.h[0] |= 1u << i;
            }
        }
    }
    *rest = r.w;
    return q.w;
}
vb_u8 __udivdi3(vb_u8 x, vb_u8 y) { vb_u8 r; return own_divide_wide(x, y, &r); }
vb_u8 __umoddi3(vb_u8 x, vb_u8 y) { vb_u8 r; own_divide_wide(x, y, &r); return r; }
vb_i8 __divdi3(vb_i8 x, vb_i8 y) { vb_u8 r, q = own_divide_wide(x < 0 ? 0 - (vb_u8)x : x, y < 0 ? 0 - (vb_u8)y : y, &r); return (x < 0) != (y < 0) ? 0 - q : q; }
vb_i8 __moddi3(vb_i8 x, vb_i8 y) { vb_u8 r; own_divide_wide(x < 0 ? 0 - (vb_u8)x : x, y < 0 ? 0 - (vb_u8)y : y, &r); return x < 0 ? 0 - r : r; }
/* counts from 0 to 63 */
vb_i8 __ashldi3(vb_i8 x, vb_i4 n)
{
    union { vb_i8 w; vb_u4 h[2]; } v;

    v.w = x;
    if (n & 32) { v.h[1] = v.h[0] << (n & 31); v.h[0] = 0; }
    else if (n != 0) { v.h[1] = v.h[1] << n | v.h[0] >> (32 - n); v.h[0] <<= n; }
    return v.w;
}
vb_u8 __lshrdi3(vb_u8 x, vb_i4 n)
{
    union { vb_u8 w; vb_u4 h[2]; } v;

    v.w = x;
    if (n & 32) { v.h[0] = v.h[1] >> (n & 31); v.h[1] = 0; }
    else if (n != 0) { v.h[0] = v.h[0] >> n | v.h[1] << (32 - n); v.h[1] >>= n; }
    return v.w;
}
vb_i8 __ashrdi3(vb_i8 x, vb_i4 n)
{
    vb_u8 v = __lshrdi3(x, n);

    return x < 0 && n != 0 ? (vb_i8)(v | ~__lshrdi3(~(vb_u8)0, n)) : (vb_i8)v;
}
#endif

/* values in slots. A number in a Variant has nothing to release */
#define VT(a) (*(vb_u2 *)(a))
#define VB_PLAIN(t) ((t) < 32 && (0x120CFF >> (t) & 1))
/* MOVE reads the parts one by one, because a read of 16 bytes waits for the two writes that often come just before it */
#ifdef _WIN64
#define CLEAR(a) { I8(a) = 0; I8((a) + 8) = 0; I8((a) + 16) = 0; }
#define MOVE(a, from) { vb_i8 vb_1 = *(volatile vb_i8 *)(from), vb_2 = *(volatile vb_i8 *)((from) + 8); I8((a) + 16) = I8((from) + 16); I8((a) + 8) = vb_2; I8(a) = vb_1; }
#else
#define CLEAR(a) { I4(a) = 0; I4((a) + 4) = 0; I4((a) + 8) = 0; }
#define MOVE(a, from) { vb_i8 vb_1 = *(volatile vb_i8 *)(from); I8((a) + 8) = I8((from) + 8); I8(a) = vb_1; }
#endif
#define RELEASE(type, a) { if (P(a) != 0) own_release(type, a); }
/* an odd address is a lock and not an array, see LockArray in mdArrays */
#define RELEASE_ARRAY(type, a) { vb_ptr q = P(a); if (q & 1 && !(A_FLAGS(q - 1) & 0x1000)) A_LOCKS(q - 1)--; else if (q != 0) own_release(type, a); }
#define LOCK_ARRAY(a, variable) { vb_ptr q = P(variable); if (q != 0) { if (A_FLAGS(q) & 0x10) q = 0; else { A_LOCKS(q)++; q++; } } P(a) = q; }
#define RELEASE_TEXT(a) { vb_ptr v = P(a); if (v != 0) f_SysFreeString(v); }
#define RELEASE_VAR(a) { if (!VB_PLAIN(VT(a))) own_release(11, a); }
#define ADD_REFERENCE(o) own_add_reference(o);
#define RELEASE_REFERENCE(o) own_release_reference(o);
#define RELEASE_OBJECT(a) { vb_ptr o = P(a); RELEASE_REFERENCE(o) }
#define LOAD_OBJECT(a, from) { vb_ptr o = P(from); P(a) = o; ADD_REFERENCE(o) }
#define LOAD_VALUE(a, x) { P(a) = x; ADD_REFERENCE(x) }
/* first the new value, because the old one can lead to this variable */
#define STORE_OBJECT(a, from) { vb_ptr w = a, o = P(w); P(w) = P(from); RELEASE_REFERENCE(o) }

/* text. The number of its bytes is in front of the first character, and 0 is an empty text too */
void *memcpy(void *to, const void *from, vb_uptr size);
#define VB_SIZE(x) ((x) == 0 ? 0 : I4((x) - 4))
#define COPY_BYTES(to, from, n) memcpy((void *)(to), (void *)(from), n)

/* a text that needs no memory of its own */
typedef struct {
    vb_i4 n;
    vb_u2 s[14];
} vb_short;

VB_INLINE vb_ptr vb_copy(vb_ptr x)
{
    return x == 0 ? 0 : f_SysAllocStringByteLen(x, I4(x - 4));
}

/* the slot at a gets the text x and y */
VB_INLINE vb_i4 vb_concat(vb_ptr a, vb_ptr x, vb_ptr y)
{
    vb_i4 n = VB_SIZE(x), m = VB_SIZE(y);
    vb_ptr r = f_SysAllocStringByteLen(0, n + m);
    if (r == 0) return VB_ERR_SPACE;
    if (n != 0) COPY_BYTES(r, x, n);
    if (m != 0) COPY_BYTES(r + n, y, m);
    P(a) = r;
    return 0;
}

/* the text in the variable at a gets y at its end, often without moving */
VB_INLINE vb_i4 vb_append(vb_ptr a, vb_ptr y)
{
    vb_ptr x = P(a);
    vb_i4 n = VB_SIZE(x), m = VB_SIZE(y);
    if (x == 0 || x == y || ((n | m) & 1) != 0) {
        vb_i4 e = vb_concat(a, x, y);
        if (e == 0 && x != 0) f_SysFreeString(x);
        return e;
    }
    if (m == 0) return 0;
    if (!f_SysReAllocStringLen(a, 0, (vb_u4)(n + m) >> 1)) return VB_ERR_SPACE;
    COPY_BYTES(P(a) + n, y, m);
    return 0;
}

VB_INLINE void vb_store_text(vb_ptr a, vb_ptr y)
{
    vb_ptr x = P(a);
    if (x != y) {
        P(a) = vb_copy(y);
        if (x != 0) f_SysFreeString(x);
    }
}

/* a gets the text of a slot */
#define MOVE_TEXT(a, from) { vb_ptr w = a, v = P(w); P(w) = P(from); if (v != 0) f_SysFreeString(v); }

/* less than 0, 0 or more */
VB_INLINE vb_i4 vb_compare(vb_ptr x, vb_ptr y)
{
    vb_i4 n = VB_SIZE(x), m = VB_SIZE(y), k = n < m ? n : m, i;
    for (i = 0; i + 1 < k; i += 2) {
        if (VT(x + i) != VT(y + i)) return (vb_i4)VT(x + i) - (vb_i4)VT(y + i);
    }
    if (i < k && U1(x + i) != U1(y + i)) return (vb_i4)U1(x + i) - (vb_i4)U1(y + i);
    return n - m;
}

VB_INLINE vb_i4 vb_same(vb_ptr x, vb_ptr y)
{
    vb_i4 n = VB_SIZE(x), i;
    if (n != VB_SIZE(y)) return 0;
    for (i = 0; i + 3 < n; i += 4) {
        if (I4(x + i) != I4(y + i)) return 0;
    }
    for (; i < n; i++) {
        if (U1(x + i) != U1(y + i)) return 0;
    }
    return 1;
}

VB_INLINE vb_ptr vb_format_i4(vb_short *t, vb_i4 x)
{
    vb_u2 s[12];
    vb_u4 v = x < 0 ? 0 - (vb_u4)x : (vb_u4)x;
    vb_i4 i = 12, n = 0;
    do { s[--i] = (vb_u2)('0' + v % 10); v /= 10; } while (v != 0);
    if (x < 0) s[--i] = '-';
    while (i < 12) t->s[n++] = s[i++];
    t->s[n] = 0;
    t->n = n * 2;
    return (vb_ptr)t->s;
}

/* n characters from the address x. A longer text is in memory of its own, which the slot at a gets */
VB_INLINE vb_ptr vb_part(vb_short *t, vb_ptr a, vb_ptr x, vb_i4 n)
{
    vb_i4 i;
    P(a) = 0;
    if (n > 13) return P(a) = f_SysAllocStringByteLen(x, n * 2);
    for (i = 0; i < n; i++) t->s[i] = VT(x + i * 2);
    t->s[n] = 0;
    t->n = n * 2;
    return (vb_ptr)t->s;
}

/* Left, Right and Mid when the parameters are right. The number of characters of x is n */
#define LEFT_TEXT(r, t, a, x, count, p) { vb_ptr v = x; vb_i4 m = count, n = VB_SIZE(v) >> 1; if (m < 0) FAIL(p, VB_ERR_CALL) r = vb_part(&t, a, v, m < n ? m : n); }
#define RIGHT_TEXT(r, t, a, x, count, p) { vb_ptr v = x; vb_i4 m = count, n = VB_SIZE(v) >> 1; if (m < 0) FAIL(p, VB_ERR_CALL) if (m > n) m = n; r = vb_part(&t, a, v + (n - m) * 2, m); }
#define MID_TEXT(r, t, a, x, start, count, p) { vb_ptr v = x; vb_i4 f = start, m = count, n = VB_SIZE(v) >> 1; if (f < 1 || m < 0) FAIL(p, VB_ERR_CALL) if (--f > n) f = n; n -= f; r = vb_part(&t, a, v + f * 2, m < n ? m : n); }
#define CHARACTER(r, t, c) { t.s[0] = (vb_u2)(c); t.s[1] = 0; t.n = 2; r = (vb_ptr)t.s; }

/* the position of y in x from start on */
VB_INLINE vb_i4 vb_find(vb_i4 start, vb_ptr x, vb_ptr y)
{
    vb_i4 n = VB_SIZE(x) >> 1, m = VB_SIZE(y) >> 1, i, j;
    if (n == 0) return 0;
    if (m == 0) return start;
    for (i = start - 1; i <= n - m; i++) {
        if (VT(x + i * 2) == VT(y)) {
            for (j = 1; j < m && VT(x + (i + j) * 2) == VT(y + j * 2); j++) { }
            if (j == m) return i + 1;
        }
    }
    return 0;
}

/* Variants. The functions work with the most frequent types, for all others they return 0 and the VM has to do it */
VB_INLINE vb_i4 vb_load_var(vb_ptr a, vb_ptr from)
{
    vb_u4 t = VT(from);
    if (VB_PLAIN(t)) {
        MOVE(a, from)
        return 1;
    }
    if (t != 8) return 0;
    I8(a) = 8;
    P(a + 8) = vb_copy(P(from + 8));
    return 1;
}

static void own_load_var(vb_ptr a, vb_ptr from);
#define LOAD_VAR(a, from) if (!vb_load_var(a, from)) own_load_var(a, from);

VB_INLINE vb_i4 vb_store_var(vb_ptr a, vb_ptr from)
{
    if (VT(a) & 0x6000) return 0;
    RELEASE_VAR(a)
    MOVE(a, from)
    return 1;
}

/* a Variant that refers to a variable */
#define REFER_VAR(a, kind, from) { vb_ptr v = from; I4(a) = kind; I4((a) + 4) = 0; P((a) + 8) = v; P((a) + 8 + VB_WORD) = 0; }
#define VB_VALUE(t) (((t) & 0x4000) == 0 && (t) != 9 && (t) != 13)
VB_INLINE vb_ptr vb_target(vb_ptr a)
{
    while (VT(a) == 0x400C) a = P(a + 8);
    return a;
}

/* the type of a Variant that has no object, which can have a default member */
VB_INLINE vb_i4 vb_var_type(vb_ptr a, vb_i4 *r)
{
    vb_u4 t = VT(a);
    if (!VB_VALUE(t)) return 0;
    *r = t;
    RELEASE_VAR(a)
    return 1;
}

/* Integer, Long and Double */
#define VB_IS_WHOLE(t) ((t) == 2 || (t) == 3)
#define VB_WHOLE(a) (VT(a) == 2 ? I2((a) + 8) : I4((a) + 8))
#define VB_REAL(a) (VT(a) == 5 ? R8((a) + 8) : (vb_r8)VB_WHOLE(a))
/* all 8 bytes are written, because MOVE reads them at once */
#define PUT_I4(a, x) I8(a) = (vb_u4)(x);
#define VAR_I2(a, x) { I8(a) = 2; PUT_I4((a) + 8, x) }
#define VAR_I4(a, x) { I8(a) = 3; PUT_I4((a) + 8, x) }
#define VAR_R8(a, x) { R8((a) + 8) = x; I8(a) = 5; }
#define VAR_BOOL(a, x) { I8(a) = 11; PUT_I4((a) + 8, x) }

/* a LongLong with a whole number. 0 when the result needs another type. Divisors are often powers of two, and x86 has no fast
   division for these numbers */
#define VB_IS_WIDE(t) ((t) == 20 || (t) == 2 || (t) == 3 || (t) == 11 || (t) == 17)
#define VB_WIDE(a) (VT(a) == 20 ? I8((a) + 8) : VT(a) == 3 ? I4((a) + 8) : VT(a) == 17 ? U1((a) + 8) : I2((a) + 8))
static VB_RARE vb_i4 own_wide_var(vb_i4 op, vb_ptr r, vb_ptr a, vb_ptr b)
{
    vb_u4 t = VT(a), u = VT(b);
    vb_i8 x, y, z;
    vb_u8 v, w, m;
    union { vb_r8 d; vb_u4 h[2]; } q;

    if (!VB_IS_WIDE(t) || !VB_IS_WIDE(u)) return 0;
    x = VB_WIDE(a);
    y = VB_WIDE(b);
    switch (op) {
    case '&': z = x & y; break;
    case '|': z = x | y; break;
    case '^': z = x ^ y; break;
    case '+':
        z = (vb_i8)((vb_u8)x + (vb_u8)y);
        if (((x ^ z) & (y ^ z)) < 0) return 0;
        break;
    case '-':
        z = (vb_i8)((vb_u8)x - (vb_u8)y);
        if (((x ^ y) & (x ^ z)) < 0) return 0;
        break;
    case '*':
        v = x < 0 ? 0 - (vb_u8)x : (vb_u8)x;
        w = y < 0 ? 0 - (vb_u8)y : (vb_u8)y;
        if (v >> 32 != 0 && w >> 32 != 0) return 0;
        m = (vb_u8)(vb_u4)(v >> 32) * (vb_u4)w + (vb_u8)(vb_u4)(w >> 32) * (vb_u4)v;
        if (m >> 32 != 0) return 0;
        m <<= 32;
        v = (vb_u8)(vb_u4)v * (vb_u4)w;
        w = m + v;
        if (w < m || w > ((vb_u8)1 << 63) - ((x < 0) == (y < 0))) return 0;
        z = (x < 0) == (y < 0) ? (vb_i8)w : (vb_i8)(0 - w);
        break;
    default:
        if (y == 0 || y == -1) return 0;
        if (x >= 0 && y > 0 && (y & (y - 1)) == 0) {
            q.d = vb_wide_r8(y);
            z = op == '%' ? x & (y - 1) : x >> ((q.h[1] >> 20) - 1023);
        } else {
            z = op == '%' ? x % y : x / y;
        }
    }
    I8(r) = 20;
    I8(r + 8) = z;
    return 1;
}

/* r gets the result, it can be the place of a */
VB_INLINE vb_i4 vb_calculate_var(vb_i4 op, vb_ptr r, vb_ptr a, vb_ptr b)
{
    vb_u4 t = VT(a), u = VT(b);
    vb_r8 z, x, y;
    if (!(VB_IS_WHOLE(t) || t == 5) || !(VB_IS_WHOLE(u) || u == 5)) return op != '/' && (t == 20 || u == 20) ? own_wide_var(op, r, a, b) : 0;
    if (op != '/' && t != 5 && u != 5) {
        vb_i4 v = VB_WHOLE(a), w = VB_WHOLE(b);
        vb_i8 s = op == '+' ? (vb_i8)v + w : op == '-' ? (vb_i8)v - w : VB_MUL(v, w);
        if (s == (vb_i4)s) {
            v = (vb_i4)s;
            if (t == 2 && u == 2 && v == (vb_i2)v) VAR_I2(r, v) else VAR_I4(r, v)
            return 1;
        }
    }
    x = VB_REAL(a);
    y = VB_REAL(b);
    if (op == '/') {
        if (y == 0) return 0;
        z = x / y;
    } else {
        z = op == '+' ? x + y : op == '-' ? x - y : x * y;
    }
    if (!VB_FINITE(z)) return 0;
    VAR_R8(r, z)
    return 1;
}

/* whole numbers and And, Or, Xor, \ and Mod */
VB_INLINE vb_i4 vb_combine_var(vb_i4 op, vb_ptr r, vb_ptr a, vb_ptr b)
{
    vb_u4 t = VT(a), u = VT(b);
    vb_i4 x, y;
    if (t == 11 && u == 11 && op != '\\' && op != '%') {
        x = I2(a + 8);
        y = I2(b + 8);
        VAR_BOOL(r, op == '&' ? x & y : op == '|' ? x | y : x ^ y)
        return 1;
    }
    if (!VB_IS_WHOLE(t) || !VB_IS_WHOLE(u)) return t == 20 || u == 20 ? own_wide_var(op, r, a, b) : 0;
    x = VB_WHOLE(a);
    y = VB_WHOLE(b);
    if (op == '\\' || op == '%') {
        if (y == 0 || y == -1) return 0;
        x = op == '%' ? x % y : x / y;
    } else {
        x = op == '&' ? x & y : op == '|' ? x | y : x ^ y;
    }
    if (t == 2 && u == 2) VAR_I2(r, x) else VAR_I4(r, x)
    return 1;
}

/* the result is in r: less than 0, 0 or more */
VB_INLINE vb_i4 vb_compare_var(vb_ptr a, vb_ptr b, vb_i4 *r)
{
    vb_u4 t = VT(a), u = VT(b);
    if (t == 8 && u == 8) {
        *r = vb_compare(P(a + 8), P(b + 8));
        return 1;
    }
    if (VB_IS_WHOLE(t) && VB_IS_WHOLE(u)) {
        vb_i4 x = VB_WHOLE(a), y = VB_WHOLE(b);
        *r = x < y ? -1 : x > y;
        return 1;
    }
    if ((VB_IS_WHOLE(t) || t == 5) && (VB_IS_WHOLE(u) || u == 5)) {
        vb_r8 x = VB_REAL(a), y = VB_REAL(b);
        if (!(x < y || x >= y)) return 0;
        *r = x < y ? -1 : x > y;
        return 1;
    }
    if ((t == 20 || u == 20) && VB_IS_WIDE(t) && VB_IS_WIDE(u)) {
        vb_i8 x = VB_WIDE(a), y = VB_WIDE(b);
        *r = x < y ? -1 : x > y;
        return 1;
    }
    return 0;
}

VB_SHARE void *list_methods[12];
/* a member of a Collection by its place in the interface: 7 Item, 8 Add, 9 Count, 10 Remove. The Variant at a has the
   object, the n arguments are behind it. The result replaces the object */
#define VB_METHOD(o, i, params) ((vb_i4 (VB_CALL *)params)(*(vb_ptr **)(o))[i])
VB_INLINE vb_i4 vb_collection(vb_ptr a, vb_i4 member, vb_i4 n)
{
    static vb_i4 missing[VB_VARIANT / 4] = {10, 0, (vb_i4)0x80020004, 0};
    vb_i4 r[VB_VARIANT / 4], i, e;
    vb_ptr v = vb_target(a), o = P(v + 8), arg[5];
    vb_u4 t = VT(v);
    if (t == 0x4009) o = P(o);
    else if (t != 9) return 0;
    if (o == 0 || P(o) != (vb_ptr)list_methods) return 0;
    for (i = 1; i < 5; i++) arg[i] = i <= n ? vb_target(a + i * VB_SLOT) : (vb_ptr)missing;
    r[0] = 0;
    if (member == 7) e = VB_METHOD(o, 7, (vb_ptr, vb_ptr, vb_ptr))(o, arg[1], (vb_ptr)r);
    else if (member == 8) e = VB_METHOD(o, 8, (vb_ptr, vb_ptr, vb_ptr, vb_ptr, vb_ptr))(o, arg[1], arg[2], arg[3], arg[4]);
    else if (member == 9) { r[0] = 3; e = VB_METHOD(o, 9, (vb_ptr, vb_ptr))(o, (vb_ptr)(r + 2)); }
    else e = VB_METHOD(o, 10, (vb_ptr, vb_ptr))(o, arg[1]);
    if (e < 0) return 0;
    for (i = n; i >= 0; i--) RELEASE_VAR(a + i * VB_SLOT)
    MOVE(a, (vb_ptr)r)
    return 1;
}

/* For Each with the enumerator of an object. The item goes to the slot after the one of the loop */
VB_INLINE vb_i4 vb_next(vb_ptr a, vb_i4 *r)
{
    vb_ptr o = P(a + 8);
    vb_i4 n;
    if (VT(a) != 13 || o == 0) return 0;
    RELEASE_VAR(a + VB_SLOT)
    I4(a + VB_SLOT) = 0;
    *r = -(((vb_i4 (VB_CALL **)(vb_ptr, vb_i4, vb_ptr, vb_i4 *))P(o))[3](o, 1, a + VB_SLOT, &n) == 0);
    return 1;
}

/* from a Variant to a number */
VB_INLINE vb_i4 vb_var_i4(vb_ptr a, vb_i4 *r)
{
    vb_u4 t = VT(a);
    if (t == 3) *r = I4(a + 8);
    else if (t == 2 || t == 11) *r = I2(a + 8);
    else if (t == 17) *r = U1(a + 8);
    else if (t == 0) *r = 0;
    else return 0;
    return 1;
}

VB_INLINE vb_i4 vb_var_bool(vb_ptr a, vb_i4 *r)
{
    if (VT(a) == 5) *r = -(R8(a + 8) != 0);
    else if (vb_var_i4(a, r)) *r = -(*r != 0);
    else return 0;
    return 1;
}

VB_INLINE vb_i4 vb_var_i2(vb_ptr a, vb_i4 *r)
{
    return vb_var_i4(a, r) && *r == (vb_i2)*r;
}

VB_INLINE vb_i4 vb_var_u1(vb_ptr a, vb_i4 *r)
{
    return VT(a) != 11 && vb_var_i4(a, r) && *r == (vb_u1)*r;
}

VB_INLINE vb_i4 vb_var_r8(vb_ptr a, vb_r8 *r)
{
    vb_i4 n;
    if (VT(a) == 5) {
        *r = R8(a + 8);
        return 1;
    }
    if (!vb_var_i4(a, &n)) return 0;
    *r = n;
    return 1;
}


static void own_disconnect(vb_ptr variable);
static void own_disconnect_elements(vb_ptr variable, vb_i4 first, vb_i4 last);
static vb_i4 own_get_enumerator(vb_ptr o, vb_ptr *r);

static vb_i4 own_error(vb_i4 h)
{
    if (h >= 0) return 0;
    switch ((vb_u4)h) {
    case 0x80020005u: case 0x80020008u: return VB_ERR_TYPE;
    case 0x8002000Au: return VB_ERR_OVERFLOW;
    case 0x80020012u: return VB_ERR_ZERO;
    case 0x80020003u: case 0x80020006u: return VB_ERR_MEMBER;
    case 0x8002000Bu: return VB_ERR_SUBSCRIPT;
    case 0x8007000Eu: return VB_ERR_MEMORY;
    case 0x80070057u: return VB_ERR_CALL;
    }
    return ((vb_u4)h >> 16) == 0x800A ? h & 0xFFFF : h;
}

/* types */
static vb_i4 own_size(vb_i4 t)
{
    static const vb_u1 sizes[14] = {2, 1, 2, 4, 8, 4, 8, 8, 8, VB_WORD, VB_WORD, VB_VARIANT, VB_WORD, VB_WORD};
    return t < VB_FIRST_TYPE ? sizes[t] : TYPE(t).size;
}

/* the type of the instructions for a value */
static vb_i4 own_slot(vb_i4 t)
{
    switch (KIND(t)) {
    case 0: return t;
    case K_OBJECT: case K_SINK: return T_OBJ;
    case K_ARRAY: case K_FIXED: return T_ARR;
    }
    return T_REC;
}

static vb_i4 own_is_owned(vb_i4 t)
{
    return t < VB_FIRST_TYPE ? t == T_STR || t == T_OBJ || t == T_VAR : TYPE(t).owned;
}

static vb_i4 own_kind(vb_i4 t)
{
    static const vb_u1 kinds[14] = {11, 17, 2, 3, 20, 4, 5, 6, 7, 8, 9, 12, 12, 12};
    return kinds[own_slot(t)];
}

static vb_i4 own_type(vb_i4 vt)
{
    switch (vt) {
    case 2: return T_INT;
    case 3: return T_LONG;
    case 4: return T_SNG;
    case 5: return T_DBL;
    case 6: return T_CUR;
    case 7: return T_DATE;
    case 8: return T_STR;
    case 9: case 13: return T_OBJ;
    case 11: return T_BOOL;
    case 17: return T_BYTE;
    case 20: return T_PTR;
    }
    return T_VAR;
}

static void own_clear(vb_i4 t, vb_ptr p);

/* arrays are those of Windows. The type of an element that is a UDT is in front of the descriptor */

static vb_i4 own_element(vb_ptr v)
{
    vb_i4 f = A_FLAGS(v);
    if (f & 0x80) return own_type(I4(v - 4) & 0xFFFF);
    if (f & 0x100) return T_STR;
    if (f & 0x600) return T_OBJ;
    if (f & 0x820) return T_VAR;
    return I4(v - 4);
}

static vb_i4 own_count(vb_ptr v)
{
    vb_i4 i, n = 1;
    if (v == 0) return 0;
    for (i = 0; i < A_DIMS(v); i++) n *= A_COUNT(v, i);
    return n;
}

static vb_i4 own_new_descriptor(vb_i4 t, const vb_i4 *bounds, vb_i4 dims, vb_ptr *r)
{
    vb_i4 s = own_slot(t), h, i;
    vb_ptr v;
    *r = 0;
    h = s == T_REC ? f_SafeArrayAllocDescriptor(dims, (vb_ptr)r) : f_SafeArrayAllocDescriptorEx(own_kind(t), dims, (vb_ptr)r);
    if (h != 0) return VB_ERR_MEMORY;
    v = *r;
    if (s == T_REC) I4(v - 4) = t;
    A_FLAGS(v) |= s == T_STR ? 0x100 : s == T_OBJ ? 0x400 : s == T_VAR ? 0x800 : 0;
    A_SIZE(v) = own_size(t);
    for (i = 0; i < dims; i++) {
        A_COUNT(v, dims - 1 - i) = bounds[2 * i + 1] - bounds[2 * i] + 1;
        A_FIRST(v, dims - 1 - i) = bounds[2 * i];
    }
    return 0;
}

static vb_i4 own_new_array(vb_i4 t, const vb_i4 *bounds, vb_i4 dims, vb_ptr *r)
{
    vb_i4 i;
    vb_r8 n = own_size(t);
    *r = 0;
    for (i = 0; i < dims; i++) {
        if (bounds[2 * i + 1] < bounds[2 * i] - 1) return VB_ERR_SUBSCRIPT;
        n *= (vb_r8)bounds[2 * i + 1] - bounds[2 * i] + 1;
    }
    if (n > 2147483647.0 || own_new_descriptor(t, bounds, dims, r) != 0) return VB_ERR_MEMORY;
    if (f_SafeArrayAllocData(*r) != 0) {
        f_SafeArrayDestroyDescriptor(*r);
        *r = 0;
        return VB_ERR_MEMORY;
    }
    return 0;
}

static void own_clear_elements(vb_ptr v, vb_i4 first)
{
    vb_i4 t = own_element(v), n, i;
    if (t < VB_FIRST_TYPE || !own_is_owned(t)) return;
    n = own_count(v);
    for (i = first; i < n; i++) own_clear(t, A_DATA(v) + i * A_SIZE(v));
}

/* in the hidden part before the descriptor of an array inside a UDT */
#define VB_VIEW_MARK 0x77656956
static void own_release_array(vb_ptr v)
{
    if (v == 0) return;
    if (v & 1) {
        /* a lock, see LockArray. The variable of the array can be gone */
        v--;
        if (--A_LOCKS(v) != 0 || !(A_FLAGS(v) & 0x1000)) return;
        A_FLAGS(v) &= ~0x1000;
    } else if (A_LOCKS(v) != 0) {
        A_FLAGS(v) |= 0x1000;
        return;
    }
    if (A_FLAGS(v) & 2) {
        vb_i4 t = own_element(v), i, n;
        if (!own_is_owned(t)) return;
        n = own_count(v);
        for (i = 0; i < n; i++) own_clear(t, A_DATA(v) + i * A_SIZE(v));
        return;
    }
    if (A_FLAGS(v) & 1) {
        /* a descriptor that the program has made in a variable stays there */
        if (A_FLAGS(v) & 0x40 || I4(v - 16) == VB_VIEW_MARK) f_SafeArrayDestroyDescriptor(v);
        return;
    }
    own_clear_elements(v, 0);
    A_FLAGS(v) &= ~0x10;
    f_SafeArrayDestroy(v);
}

/* what a variable or a slot owns, which is empty after that */
static void own_release_var(vb_ptr a);
static void own_release(vb_i4 t, vb_ptr a)
{
    vb_ptr v = P(a);
    switch (own_slot(t)) {
    case T_STR:
        P(a) = 0;
        if (v != 0) f_SysFreeString(v);
        break;
    case T_VAR:
        own_release_var(a);
        break;
    case T_OBJ:
        if (KIND(t) == K_SINK) own_disconnect(a);
        P(a) = 0;
        own_release_reference(v);
        break;
    case T_ARR:
        if (t >= VB_FIRST_TYPE && KIND(TYPE(t).element) == K_SINK) own_disconnect(a);
        P(a) = 0;
        own_release_array(v);
        break;
    case T_REC:
        P(a) = 0;
        if (v != 0) {
            if (own_is_owned(t)) own_clear(t, v);
            FREE(v);
        }
        break;
    }
}

/* the same for a value inside a UDT or an array */
static void own_clear(vb_i4 t, vb_ptr p)
{
    vb_i4 i;
    if (!own_is_owned(t)) {
        own_zero(p, own_size(t));
        return;
    }
    switch (KIND(t)) {
    case K_RECORD:
        for (i = 0; i < TYPE(t).count; i++) own_clear(TYPE(t).list[2 * i], p + TYPE(t).list[2 * i + 1]);
        break;
    case K_FIXED:
        for (i = 0; i < TYPE(t).size; i += own_size(TYPE(t).element)) own_clear(TYPE(t).element, p + i);
        break;
    default:
        own_release(t, p);
    }
}

/* a UDT gets the values of another one, whose memory is released */
static void own_move_record(vb_i4 t, vb_ptr to, vb_ptr from)
{
    own_clear(t, to);
    COPY_BYTES(to, from, own_size(t));
    FREE(from);
}

/* memory for a UDT, a fixed-length String or an array with bounds */
static vb_ptr own_allocate(vb_i4 t)
{
    vb_ptr v = 0;
    if (KIND(t) != K_FIXED) return NEW(TYPE(t).size);
    if (own_new_array(TYPE(t).element, TYPE(t).list, TYPE(t).count, &v) == 0) A_FLAGS(v) |= 0x10;
    return v;
}

/* an array with bounds in memory of the program, which is filled with zeros. The elements come after the descriptor */
#define VB_HEAD(dims) (16 + ((8 + 2 * VB_WORD + 8 * (dims) + 15) & ~15))
static vb_ptr own_place_array(vb_i4 t, vb_ptr memory)
{
    vb_i4 element = TYPE(t).element, s = own_slot(element), i, n = TYPE(t).count;
    vb_ptr v = memory + 16;
#ifdef VB_LEAKS
    own_zero(memory, VB_HEAD(n) + own_size(t));
#endif
    I4(v - 4) = s == T_REC ? element : own_kind(element);
    A_DIMS(v) = (vb_u2)n;
    A_FLAGS(v) = (vb_u2)(0x12 | (s == T_REC ? 0 : 0x80) | (s == T_STR ? 0x100 : s == T_OBJ ? 0x400 : s == T_VAR ? 0x800 : 0));
    A_SIZE(v) = own_size(element);
    A_LOCKS(v) = 0;
    A_DATA(v) = memory + VB_HEAD(n);
    for (i = 0; i < n; i++) {
        A_COUNT(v, n - 1 - i) = TYPE(t).list[2 * i + 1] - TYPE(t).list[2 * i] + 1;
        A_FIRST(v, n - 1 - i) = TYPE(t).list[2 * i];
    }
    return v;
}

static void own_load_var(vb_ptr a, vb_ptr from);

/* a Variant from outside can refer to another value. Then the copy is used */
static vb_ptr own_take_variant(vb_ptr a, vb_ptr copy)
{
    if (!(VT(a) & 0x4000)) return a;
    own_load_var(copy, a);
    return copy;
}

/* copies a value to memory that has none yet */
static vb_ptr own_copy_array(vb_ptr v);
static void own_copy(vb_i4 t, vb_ptr from, vb_ptr to)
{
    vb_i4 i;
    if (!own_is_owned(t)) {
        COPY_BYTES(to, from, own_size(t));
        return;
    }
    switch (KIND(t)) {
    case K_RECORD:
        COPY_BYTES(to, from, TYPE(t).size);
        for (i = 0; i < TYPE(t).count; i++) {
            vb_i4 f = TYPE(t).list[2 * i], n = TYPE(t).list[2 * i + 1];
            if (own_is_owned(f)) own_copy(f, from + n, to + n);
        }
        return;
    case K_FIXED:
        for (i = 0; i < TYPE(t).size; i += own_size(TYPE(t).element)) own_copy(TYPE(t).element, from + i, to + i);
        return;
    }
    switch (own_slot(t)) {
    case T_STR:
        P(to) = vb_copy(P(from));
        break;
    case T_VAR:
        own_load_var(to, from);
        break;
    case T_OBJ:
        P(to) = P(from);
        own_add_reference(P(to));
        break;
    case T_ARR:
        P(to) = own_copy_array(P(from));
        break;
    }
}

static vb_ptr own_copy_array(vb_ptr v)
{
    vb_i4 t, i, n, bounds[2 * 60];
    vb_ptr r = 0;
    if (v == 0) return 0;
    t = own_element(v);
    if (t < VB_FIRST_TYPE && t != T_VAR) {
        if (f_SafeArrayCopy(v, (vb_ptr)&r) == 0 && r != 0) A_FLAGS(r) &= ~0x11;
        return r;
    }
    n = A_DIMS(v);
    for (i = 0; i < n; i++) {
        bounds[2 * i] = A_FIRST(v, n - 1 - i);
        bounds[2 * i + 1] = bounds[2 * i] + A_COUNT(v, n - 1 - i) - 1;
    }
    if (own_new_array(t, bounds, n, &r) == 0) {
        n = own_count(v);
        for (i = 0; i < n; i++) own_copy(t, A_DATA(v) + i * A_SIZE(v), A_DATA(r) + i * A_SIZE(r));
    }
    return r;
}

/* the old value goes after the copy, because the new one can be a part of it */
static vb_i4 x_copy_record(vb_ptr a, vb_i4 t)
{
    vb_i4 buffer[64];
    vb_ptr from = P(a), to = P(a + VB_SLOT), v = (vb_ptr)buffer;
    if (from == to) return 0;
    if (TYPE(t).size > (vb_i4)sizeof(buffer) && (v = NEW(TYPE(t).size)) == 0) return VB_ERR_MEMORY;
    own_copy(t, from, v);
    own_clear(t, to);
    COPY_BYTES(to, v, TYPE(t).size);
    if (v != (vb_ptr)buffer) FREE(v);
    return 0;
}

/* UDTs in a Variant. Windows copies and releases them with the methods of IRecordInfo */
typedef struct {
    const void *const *table;
    vb_i4 references;
    vb_i4 type;
} vb_record_info;

#define VB_INFO(a) ((vb_record_info *)(a))
static vb_i4 VB_CALL r_add(vb_ptr o) { return ++VB_INFO(o)->references; }
static vb_i4 VB_CALL r_query(vb_ptr o, vb_ptr id, vb_ptr *r) { *r = o; r_add(o); return 0; }
static vb_i4 VB_CALL r_release(vb_ptr o)
{
    vb_i4 n = --VB_INFO(o)->references;
    if (n == 0) FREE(o);
    return n;
}
static vb_i4 VB_CALL r_init(vb_ptr o, vb_ptr p) { own_zero(p, TYPE(VB_INFO(o)->type).size); return 0; }
static vb_i4 VB_CALL r_clear(vb_ptr o, vb_ptr p) { own_clear(VB_INFO(o)->type, p); return 0; }
static vb_i4 VB_CALL r_copy(vb_ptr o, vb_ptr from, vb_ptr to)
{
    if (from == to) return 0;
    own_clear(VB_INFO(o)->type, to);
    own_copy(VB_INFO(o)->type, from, to);
    return 0;
}
static vb_i4 VB_CALL r_guid(vb_ptr o, vb_ptr p) { own_zero(p, 16); return 0; }
static vb_i4 VB_CALL r_name(vb_ptr o, vb_ptr *r) { *r = vb_copy(TYPE(VB_INFO(o)->type).names[0]); return 0; }
static vb_i4 VB_CALL r_size(vb_ptr o, vb_i4 *r) { *r = TYPE(VB_INFO(o)->type).size; return 0; }
static vb_i4 VB_CALL r_type_info(vb_ptr o, vb_ptr *r) { *r = 0; return 0x80004001; }
static vb_i4 VB_CALL r_get(vb_ptr o, vb_ptr p, vb_ptr name, vb_ptr v) { return 0x80004001; }
static vb_i4 VB_CALL r_get_reference(vb_ptr o, vb_ptr p, vb_ptr name, vb_ptr v, vb_ptr *r) { return 0x80004001; }
static vb_i4 VB_CALL r_put(vb_ptr o, vb_i4 flags, vb_ptr p, vb_ptr name, vb_ptr v) { return 0x80004001; }
static vb_i4 VB_CALL r_names(vb_ptr o, vb_i4 *n, vb_ptr names) { *n = 0; return 0; }
static vb_i4 VB_CALL r_matches(vb_ptr o, vb_ptr other) { return VB_INFO(o)->table == VB_INFO(other)->table && VB_INFO(o)->type == VB_INFO(other)->type; }
static vb_ptr VB_CALL r_create(vb_ptr o) { return NEW(TYPE(VB_INFO(o)->type).size); }
static vb_i4 VB_CALL r_create_copy(vb_ptr o, vb_ptr from, vb_ptr *r)
{
    *r = r_create(o);
    if (*r == 0) return 0x8007000E;
    own_copy(VB_INFO(o)->type, from, *r);
    return 0;
}
static vb_i4 VB_CALL r_destroy(vb_ptr o, vb_ptr p)
{
    if (p != 0) { own_clear(VB_INFO(o)->type, p); FREE(p); }
    return 0;
}
static const void *const vb_record_table[19] = { (void *)r_query, (void *)r_add, (void *)r_release, (void *)r_init, (void *)r_clear, (void *)r_copy, (void *)r_guid, (void *)r_name, (void *)r_size, (void *)r_type_info, (void *)r_get, (void *)r_get_reference, (void *)r_put, (void *)r_put, (void *)r_names, (void *)r_matches, (void *)r_create, (void *)r_create_copy, (void *)r_destroy };

static vb_i4 x_record_to_var(vb_ptr a, vb_i4 t)
{
    vb_ptr from = P(a), to = NEW(TYPE(t).size), info = NEW(sizeof(vb_record_info));
    if (to == 0 || info == 0) return VB_ERR_MEMORY;
    own_copy(t, from, to);
    VB_INFO(info)->table = vb_record_table;
    VB_INFO(info)->references = 1;
    VB_INFO(info)->type = t;
    I4(a) = 36;
    I4(a + 4) = 0;
    P(a + 8) = to;
    P(a + 8 + VB_WORD) = info;
    return 0;
}

static vb_i4 x_var_record(vb_ptr a, vb_i4 t)
{
    vb_ptr v = vb_target(P(a)), info;
    if (VT(v) != 36) return 13;
    info = P(v + 8 + VB_WORD);
    if (VB_INFO(info)->table != vb_record_table || VB_INFO(info)->type != t) return 13;
    P(a) = P(v + 8);
    return 0;
}

/* Variants. A text that is 0 stays so, Windows would make an empty one of it */
static void own_load_var(vb_ptr a, vb_ptr from)
{
    vb_u4 t;
    from = vb_target(from);
    t = VT(from);
    I4(a) = 0;
    I4(a + 4) = 0;
    if (t == 8 && P(from + 8) == 0 || t == 0x4008 && P(P(from + 8)) == 0) {
        I4(a) = 8;
        P(a + 8) = 0;
    } else if (t & 0x4000) {
        f_VariantCopyInd(a, from);
    } else if (t & 0x2000) {
        I4(a) = t;
        P(a + 8) = own_copy_array(P(from + 8));
    } else {
        f_VariantCopy(a, from);
    }
}

static vb_i4 x_load_var(vb_ptr a, vb_ptr from)
{
    own_load_var(a, from);
    return 0;
}

static vb_i4 x_conv(vb_ptr a, vb_i4 from, vb_i4 to);
static vb_i4 x_cast(vb_ptr a, vb_i4 t);

static void own_release_var(vb_ptr a)
{
    if (VT(a) & 0x2000 && !(VT(a) & 0x4000)) own_release_array(P(a + 8));
    else if (!VB_PLAIN(VT(a))) f_VariantClear(a);
    I4(a) = 0;
}

/* whole numbers that only objects from outside have */
static vb_i4 own_is_outside(vb_i4 t)
{
    return t == 16 || t == 18 || t == 19 || (t == 20 && VB_WORD == 4) || t == 21 || t == 22 || t == 23;
}

static vb_i4 x_erase(vb_ptr a, vb_i4 t);

/* the array of the variable behind a Variant takes only arrays of the same type. As in VB6 one with a fixed size loses its
   elements */
static vb_i4 own_store_array(vb_ptr to, vb_ptr a)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_ptr p = P(to + 8), s = (vb_ptr)r;
    vb_i4 e;
    if (VT(a) == 9 || VT(a) == 13) return VB_ERR_TYPE;
    if (VT(a) != (VT(to) & 0xBFFF)) return 458;
    P(s) = p;
    if ((e = x_erase(s, 0)) != 0) return e;
    I4(a) = 0;
    if (P(p) == 0) P(p) = P(a + 8);
    else own_release_array(P(a + 8));
    return 0;
}

/* the slot at a is empty after that */
static vb_i4 x_store_var(vb_ptr to, vb_ptr a)
{
    if ((VT(to) & 0x6000) == 0x6000) return own_store_array(to, a);
    if (VT(to) & 0x4000 && own_is_outside(VT(to) & 0xBFFF)) I4(to) = 0;
    if (VT(to) & 0x4000) {
        vb_i4 t = own_type(VT(to) & 0xBFFF), e;
        vb_ptr p = P(to + 8);
        if (t == T_VAR) return x_store_var(p, a);
        if ((e = x_conv(a, T_VAR, t)) != 0) return e;
        if (t == T_STR || t == T_OBJ) {
            own_release(t, p);
            P(p) = P(a);
        } else {
            COPY_BYTES(p, a, own_size(t));
        }
        return 0;
    }
    if (VT(to) & 0x2000 && P(to + 8) != 0 && A_LOCKS(P(to + 8)) != 0) return VB_ERR_LOCKED;
    own_release_var(to);
    MOVE(to, a)
    return 0;
}

static vb_i4 x_load_array(vb_ptr a, vb_ptr from)
{
    P(a) = own_copy_array(P(from));
    return 0;
}

/* describes an array inside a UDT, own_release_array then leaves its data */
static vb_i4 x_array_view(vb_ptr a, vb_i4 t)
{
    vb_ptr v;
    if (own_new_descriptor(TYPE(t).element, TYPE(t).list, TYPE(t).count, &v) != 0) return VB_ERR_MEMORY;
    A_DATA(v) = P(a);
    A_FLAGS(v) |= 0x11;
    if (!(A_FLAGS(v) & 0x40)) I4(v - 16) = VB_VIEW_MARK;
    P(a) = v;
    return 0;
}

/* an odd address is a lock and not an array */
static vb_i4 x_array_lock(vb_ptr a)
{
    vb_ptr v = P(P(a));
    if (v != 0 && A_FLAGS(v) & 0x10) v = 0;
    if (v != 0) {
        A_LOCKS(v)++;
        v++;
    }
    P(a) = v;
    return 0;
}

static vb_i4 x_store_array(vb_ptr to, vb_ptr a)
{
    vb_ptr v = P(to);
    if (v != 0 && !(v & 1) && A_LOCKS(v) != 0) return VB_ERR_LOCKED;
    P(to) = P(a);
    own_release_array(v);
    return 0;
}

static vb_i4 x_pop_array(vb_ptr a)
{
    own_release_array(P(a));
    return 0;
}

/* the default member of the object in a Variant */
typedef struct {
    vb_ptr args;
    vb_ptr named;
    vb_i4 count;
    vb_i4 named_count;
} vb_params;

typedef struct {
    vb_u2 code;
    vb_u2 reserved;
    vb_ptr source;
    vb_ptr description;
    vb_ptr help_file;
    vb_i4 help_context;
    vb_ptr more;
    vb_ptr fill;
    vb_i4 result;
} vb_exception;

static vb_i4 own_value(vb_ptr a);

static vb_i4 x_value_var(vb_ptr a)
{
    return VB_VALUE(VT(vb_target(a))) ? 0 : own_value(a);
}

/* conversions. A Boolean has a name and is not a number as text */
static vb_ptr own_bytes(vb_ptr data, vb_i4 n)
{
    vb_i4 bounds[2];
    vb_ptr v;
    bounds[0] = 0;
    bounds[1] = n - 1;
    if (own_new_array(T_BYTE, bounds, 1, &v) != 0) return 0;
    if (n > 0) COPY_BYTES(A_DATA(v), data, n);
    return v;
}

static vb_i4 own_change(vb_ptr v, vb_i4 to, vb_ptr a)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 h;
    if (to == T_PTR && VT(v) == 5) {
        /* Windows refuses the largest ones */
        if (!(R8(v + 8) >= -9223372036854775808.0 && R8(v + 8) < 9223372036854775808.0)) return VB_ERR_OVERFLOW;
        I8(a) = vb_round_wide(R8(v + 8));
        return 0;
    }
    r[0] = 0;
    h = f_VariantChangeTypeEx((vb_ptr)r, v, VB_LOCALE, 2, own_kind(to));
    if (h < 0 && to == T_DATE && VT(v) == 8) {
        /* a number is accepted too */
        vb_i4 other;
        if (f_VariantChangeTypeEx((vb_ptr)r, v, VB_LOCALE, 2, 5) >= 0 && (other = f_VariantChangeTypeEx((vb_ptr)r, (vb_ptr)r, VB_LOCALE, 2, 7)) >= 0) h = other;
    }
    if (h < 0) return own_error(h);
    switch (to) {
    case T_BOOL: case T_INT:
        I4(a) = I2(r + 2);
        break;
    case T_BYTE:
        I4(a) = U1(r + 2);
        break;
    default:
        I8(a) = I8(r + 2);
    }
    return 0;
}

static vb_i4 own_conv_var(vb_ptr a, vb_i4 to)
{
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    vb_i4 t, e;
    if (VT(a) & 0x4000) {
        own_load_var((vb_ptr)v, a);
        MOVE(a, (vb_ptr)v)
    }
    t = VT(a);
    if (to == T_OBJ) {
        if (t != 9 && t != 13) e = VB_ERR_OBJECT;
        else {
            P(a) = P(a + 8);
            return 0;
        }
    } else if (to == T_ARR) {
        if (t == 8) {
            vb_ptr s = P(a + 8);
            P(a) = own_bytes(s, VB_SIZE(s));
            if (s != 0) f_SysFreeString(s);
            return 0;
        }
        if (t & 0x2000) {
            P(a) = P(a + 8);
            return 0;
        }
        e = VB_ERR_TYPE;
    } else {
        if ((t == 9 || t == 13) && (e = own_value(a)) != 0) {
            own_release_var(a);
            return e;
        }
        t = VT(a);
        MOVE((vb_ptr)v, a)
        if (t == 0) {
            I4(a) = 0;
            I4(a + 4) = 0;
            return 0;
        }
        if (t == own_kind(to) && to == T_STR) {
            P(a) = P(a + 8);
            return 0;
        }
        if (t == 0x2011 && to == T_STR) {
            P(a) = f_SysAllocStringByteLen(A_DATA(P(v + 2)), own_count(P(v + 2)));
            own_release_array(P(v + 2));
            return 0;
        }
        e = t == 1 ? VB_ERR_NULL : t == 10 || t & 0x2000 ? VB_ERR_TYPE : own_change((vb_ptr)v, to, a);
        if (e == 0) {
            own_release_var((vb_ptr)v);
            return 0;
        }
        MOVE(a, (vb_ptr)v)
    }
    own_release_var(a);
    return e;
}

static vb_i4 x_conv(vb_ptr a, vb_i4 from, vb_i4 to)
{
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    vb_i4 e;
    if (from == to) return 0;
    if (from == T_VAR && to == T_OBJ && (VT(vb_target(a)) & 0xBFFF) == 13) {
        /* an object without IDispatch is no Object */
        if ((e = own_conv_var(a, T_OBJ)) == 0 && P(a) != 0 && x_cast(a, T_OBJ) != 0) {
            own_release_reference(P(a));
            P(a) = 0;
            e = VB_ERR_OBJECT;
        }
        return e;
    }
    if (from == T_VAR) return own_conv_var(a, own_slot(to));
    if (to == T_VAR) {
        I8(a + 8) = I8(a);
        I4(a) = own_slot(from) == T_ARR ? 0x2000 | own_kind(TYPE(from).element) : own_kind(from);
        I4(a + 4) = 0;
        return 0;
    }
    v[0] = own_kind(from);
    v[1] = 0;
    I8(v + 2) = I8(a);
    if (own_slot(to) == T_ARR) {
        P(a) = own_bytes(P(v + 2), VB_SIZE(P(v + 2)));
        e = 0;
    } else if (own_slot(from) == T_ARR) {
        P(a) = P(v + 2) == 0 ? 0 : f_SysAllocStringByteLen(A_DATA(P(v + 2)), own_count(P(v + 2)));
        own_release_array(P(v + 2));
        return 0;
    } else {
        e = own_change((vb_ptr)v, to, a);
    }
    if (from == T_STR) {
        if (P(v + 2) != 0) f_SysFreeString(P(v + 2));
        if (e != 0) P(a) = 0;
    }
    return e;
}

/* objects whose interface can be without IDispatch keep it in a Variant */
static vb_i4 x_conv_direct(vb_ptr a, vb_i4 from, vb_i4 to)
{
    vb_i4 e;
    if (from == T_OBJ) return own_conv_var(a, T_OBJ);
    if (to == T_OBJ) {
        if ((e = own_conv_var(a, T_OBJ)) != 0) return e;
        if ((e = x_cast(a, from)) != 0) {
            own_release_reference(P(a));
            P(a) = 0;
        }
        return e;
    }
    if (to == T_VAR) {
        P(a + 8) = P(a);
        I4(a) = 13;
        I4(a + 4) = 0;
        return 0;
    }
    if ((e = x_cast(a, T_OBJ)) != 0) return e;
    return x_conv(a, T_OBJ, to);
}

/* a Variant that stays as it is, but has to hold an object */
static vb_i4 x_need_object(vb_ptr a)
{
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    if (VT(a) & 0x4000) {
        own_load_var((vb_ptr)v, a);
        MOVE(a, (vb_ptr)v)
    }
    if (VT(a) == 9 || VT(a) == 13) return 0;
    own_release_var(a);
    I4(a) = 0;
    return VB_ERR_OBJECT;
}

/* a Null in a condition is False */
static vb_i4 x_test_var(vb_ptr a)
{
    if (VT(vb_target(a)) == 1) {
        I4(a) = 0;
        return 0;
    }
    return own_conv_var(a, T_BOOL);
}

/* CLng and CStr of a value that CVErr has made */
static vb_i4 x_error_value(vb_ptr a, vb_i4 text)
{
    static const vb_u2 name[] = {'E', 'r', 'r', 'o', 'r', ' '};
    vb_short t;
    vb_i4 n;
    if (VT(a) != 10) return 0;
    /* a missing argument has the number of VB6 for it */
    if (I4(a + 8) == (vb_i4)0x80020004) n = 448;
    else if (((vb_u4)I4(a + 8) >> 16) != 0x800A) return 0;
    else n = I4(a + 8) & 0xFFFF;
    VAR_I4(a, n)
    if (text) {
        vb_format_i4(&t, n);
        I4(a) = 8;
        P(a + 8) = f_SysAllocStringByteLen(0, 12 + t.n);
        COPY_BYTES(P(a + 8), name, 12);
        COPY_BYTES(P(a + 8) + 12, t.s, t.n);
    }
    return 0;
}

static vb_i4 own_is_whole(vb_r8 x)
{
    volatile vb_r8 z = x + 6755399441055744.0;
    return x > 2251799813685248.0 || x < -2251799813685248.0 || z - 6755399441055744.0 == x;
}

/* a power, or the error for a result that is not finite. The codes are those of the instructions */
static vb_i4 own_calculate(vb_i4 code, vb_r8 *x, vb_r8 y)
{
    code &= 0xFF0;
    if (code == 0xC0) return y == 0 && *x != 0 ? VB_ERR_ZERO : VB_ERR_OVERFLOW;
    if (code != 0xF0) return VB_ERR_OVERFLOW;
    if (*x == 0 && y < 0) return VB_ERR_CALL;
    if (*x < 0 && !own_is_whole(y)) return VB_ERR_CALL;
    *x = f_pow(*x, y);
    return VB_FINITE(*x) ? 0 : VB_ERR_OVERFLOW;
}

typedef vb_i4 (VB_CALL *vb_operator)(vb_ptr, vb_ptr, vb_ptr);
/* the result replaces the left operand. After an error both are still there */
static vb_i4 own_calculate_var(vb_ptr a, vb_operator f)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_ptr b = a + VB_SLOT;
    vb_i4 h;
    if (!VB_VALUE(VT(a)) && (h = own_value(a)) != 0) return h;
    if (!VB_VALUE(VT(b)) && (h = own_value(b)) != 0) return h;
    r[0] = 0;
    h = f(a, b, (vb_ptr)r);
    if (h < 0) return own_error(h);
    own_release_var(a);
    own_release_var(b);
    MOVE(a, (vb_ptr)r)
    return 0;
}
#define X_VAR(name, f) static vb_i4 x_##name##_var(vb_ptr a) { return own_calculate_var(a, f_##f); }
X_VAR(add, VarAdd)
X_VAR(sub, VarSub)
X_VAR(mul, VarMul)
static vb_i4 x_div_var(vb_ptr a)
{
    static const vb_i4 zero[VB_VARIANT / 4] = {2, 0, 0, 0};
    vb_i4 e = own_calculate_var(a, f_VarDiv);
    /* 0 / 0 has another number */
    return e == VB_ERR_ZERO && f_VarCmp(a, (vb_ptr)zero, VB_LOCALE, 0) == 1 ? VB_ERR_OVERFLOW : e;
}
X_VAR(idiv, VarIdiv)
X_VAR(mod, VarMod)
X_VAR(pow, VarPow)
X_VAR(and, VarAnd)
X_VAR(or, VarOr)
X_VAR(xor, VarXor)
X_VAR(eqv, VarEqv)
X_VAR(imp, VarImp)
X_VAR(concat, VarCat)

static vb_i4 own_change_var(vb_ptr a, vb_i4 (VB_CALL *f)(vb_ptr, vb_ptr))
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 h;
    if (!VB_VALUE(VT(a)) && (h = own_value(a)) != 0) return h;
    r[0] = 0;
    h = f(a, (vb_ptr)r);
    if (h < 0) return own_error(h);
    own_release_var(a);
    MOVE(a, (vb_ptr)r)
    return 0;
}
static vb_i4 x_neg_var(vb_ptr a)
{
    vb_u4 t = VT(a);
    vb_i8 x;
    if (t == 2 || t == 3 || t == 11) {
        x = t == 3 ? -(vb_i8)I4(a + 8) : -I2(a + 8);
        if (t == 3 ? x == (vb_i4)x : x == (vb_i2)x) {
            if (t == 3) VAR_I4(a, (vb_i4)x) else VAR_I2(a, (vb_i4)x)
            return 0;
        }
    } else if (t == 20 && I8(a + 8) != (vb_i8)((vb_u8)1 << 63)) {
        I8(a + 8) = -I8(a + 8);
        return 0;
    }
    return own_change_var(a, f_VarNeg);
}
static vb_i4 x_not_var(vb_ptr a) { return own_change_var(a, f_VarNot); }

/* mask has 1 for less, 2 for equal and 4 for more */
static vb_i4 own_compare_var(vb_ptr a, vb_i4 mask)
{
    vb_ptr b = a + VB_SLOT;
    vb_i4 h;
    if (!VB_VALUE(VT(a)) && (h = own_value(a)) != 0) return h;
    if (!VB_VALUE(VT(b)) && (h = own_value(b)) != 0) return h;
    if (VT(a) == 8 && VT(b) == 8) {
        h = vb_compare(P(a + 8), P(b + 8));
        h = h < 0 ? 0 : h == 0 ? 1 : 2;
    } else {
        h = f_VarCmp(a, b, VB_LOCALE, 0);
        if (h < 0) return own_error(h);
    }
    own_release_var(a);
    own_release_var(b);
    if (h == 3) I4(a) = 1;
    else VAR_BOOL(a, -((mask >> h) & 1))
    return 0;
}
static vb_i4 x_eq_var(vb_ptr a) { return own_compare_var(a, 2); }
static vb_i4 x_ne_var(vb_ptr a) { return own_compare_var(a, 5); }
static vb_i4 x_lt_var(vb_ptr a) { return own_compare_var(a, 1); }
static vb_i4 x_le_var(vb_ptr a) { return own_compare_var(a, 3); }
static vb_i4 x_gt_var(vb_ptr a) { return own_compare_var(a, 4); }
static vb_i4 x_ge_var(vb_ptr a) { return own_compare_var(a, 6); }

/* Like with a pattern of ? * # [list] [!list] */
static vb_i4 own_like(vb_ptr s, vb_i4 n, vb_ptr p, vb_i4 m)
{
    vb_i4 i, r, no, found;
    while (m > 0) {
        vb_i4 c = VT(p);
        if (c == '*') {
            while (m > 0 && VT(p) == '*') { p += 2; m--; }
            if (m == 0) return 1;
            for (i = 0; i <= n; i++) {
                if ((r = own_like(s + i * 2, n - i, p, m)) != 0) return r;
            }
            return 0;
        }
        if (c == '[') {
            for (i = 1; i < m && VT(p + i * 2) != ']'; i++) { }
            if (i == m) return -1;
            if (i == 1) {
                /* [] is nothing */
                p += 4;
                m -= 2;
                continue;
            }
            no = VT(p + 2) == '!' && i > 2;
            found = 0;
            {
                vb_i4 k = no ? 2 : 1, d = n > 0 ? VT(s) : -1;
                while (k < i) {
                    vb_i4 x = VT(p + k * 2), y = x;
                    if (k + 2 < i && VT(p + k * 2 + 2) == '-') {
                        y = VT(p + k * 2 + 4);
                        if (y < x) return -1;
                        k += 2;
                    }
                    if (d >= x && d <= y) found = 1;
                    k++;
                }
            }
            if (n == 0 || found == no) return 0;
            p += (i + 1) * 2;
            m -= i + 1;
        } else {
            if (n == 0) return 0;
            if (c == '#') {
                if (VT(s) < '0' || VT(s) > '9') return 0;
            } else if (c != '?' && c != VT(s)) return 0;
            p += 2;
            m--;
        }
        s += 2;
        n--;
    }
    return n == 0;
}

static vb_i4 x_like(vb_ptr a)
{
    vb_ptr s = P(a), p = P(a + VB_SLOT);
    vb_i4 r = own_like(s, VB_SIZE(s) >> 1, p, VB_SIZE(p) >> 1);
    if (r < 0) return VB_ERR_PATTERN;
    if (s != 0) f_SysFreeString(s);
    if (p != 0) f_SysFreeString(p);
    P(a + VB_SLOT) = 0;
    I4(a) = -r;
    return 0;
}

/* arrays: the address of the variable, the bounds and the number of dimensions */
static vb_i4 own_redim(vb_ptr a, vb_i4 t, vb_i4 dims, vb_i4 preserve)
{
    vb_i4 bounds[2 * 60], i, e, n = dims & 0xFF, element = TYPE(t).element, r[2];
    vb_ptr p = P(a), v, w;
    for (i = 0; i < 2 * n; i++) bounds[i] = I4(a + VB_SLOT + i * VB_SLOT);
    for (i = 0; i < n; i++) if (bounds[2 * i + 1] < bounds[2 * i]) return VB_ERR_SUBSCRIPT;
    if (dims & 0x100) {
        /* the array in a Variant */
        p = vb_target(p);
        v = !(VT(p) & 0x2000) ? 0 : VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8);
        i = v != 0 ? own_element(v) : own_type(VT(p) & 0xFFF);
        if (!(VT(p) & 0x2000) || (dims & 0x200 && i != element)) {
            if (preserve || (VT(p) & 0x6000) == 0x6000) return VB_ERR_TYPE;
            if (v != 0 && A_LOCKS(v) != 0) return VB_ERR_LOCKED;
            e = own_new_array(element, bounds, n, &w);
            if (e != 0) return e;
            own_release_var(p);
            I4(p) = 0x2000 | own_kind(element);
            I4(p + 4) = 0;
            P(p + 8) = w;
            return 0;
        }
        element = i;
        p = VT(p) & 0x4000 ? P(p + 8) : p + 8;
    }
    v = P(p);
    if (v != 0 && (A_FLAGS(v) & 0x10 || A_LOCKS(v) != 0)) return VB_ERR_LOCKED;
    if (KIND(element) == K_SINK && preserve && v != 0 && n == 1 && bounds[0] < A_FIRST(v, 0)) {
        /* the elements of a control array keep their numbers */
        vb_i4 added = A_FIRST(v, 0) - bounds[0], count = A_COUNT(v, 0);
        r[0] = count + added;
        r[1] = bounds[0];
        if (f_SafeArrayRedim(v, (vb_ptr)r) == 0) {
            for (i = count - 1; i >= 0; i--) {
                P(A_DATA(v) + (i + added) * VB_WORD) = P(A_DATA(v) + i * VB_WORD);
                P(A_DATA(v) + i * VB_WORD) = 0;
            }
        }
    }
    if (KIND(element) == K_SINK) own_disconnect_elements(p, preserve ? bounds[1] + 1 : -2147483647 - 1, 2147483647);
    if (preserve && v != 0) {
        /* only the last upper bound can change */
        if (A_DIMS(v) != n) return VB_ERR_SUBSCRIPT;
        for (i = 0; i < n; i++) {
            if (A_FIRST(v, n - 1 - i) != bounds[2 * i] && !(dims & 0x100 && i == n - 1)) return VB_ERR_SUBSCRIPT;
            if (i < n - 1 && A_COUNT(v, n - 1 - i) != bounds[2 * i + 1] - bounds[2 * i] + 1) return VB_ERR_SUBSCRIPT;
        }
        r[0] = bounds[2 * n - 1] - bounds[2 * n - 2] + 1;
        r[1] = bounds[2 * n - 2];
        if (r[0] < A_COUNT(v, 0)) own_clear_elements(v, own_count(v) / A_COUNT(v, 0) * r[0]);
        return f_SafeArrayRedim(v, (vb_ptr)r) == 0 ? 0 : VB_ERR_MEMORY;
    }
    e = own_new_array(element, bounds, n, &w);
    if (e != 0) return e;
    P(p) = w;
    own_release_array(v);
    return 0;
}

static vb_i4 x_erase(vb_ptr a, vb_i4 t)
{
    vb_ptr p = P(a), v;
    vb_i4 i, n;
    if (t == T_VAR) {
        p = vb_target(p);
        if (VT(p) & 0x2000) {
            v = VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8);
            if (v != 0 && A_LOCKS(v) != 0) return VB_ERR_LOCKED;
            if (VT(p) & 0x4000) {
                /* the array of a variable that was passed */
                P(a) = P(p + 8);
                return x_erase(a, 0);
            }
            /* as in VB6 the Variant keeps its type */
            P(p + 8) = 0;
            own_release_array(v);
        }
        return 0;
    }
    v = P(p);
    if (v == 0) return 0;
    if (A_LOCKS(v) != 0) return VB_ERR_LOCKED;
    if (t >= VB_FIRST_TYPE && KIND(TYPE(t).element) == K_SINK) own_disconnect(p);
    if (!(A_FLAGS(v) & 0x10)) {
        P(p) = 0;
        own_release_array(v);
        return 0;
    }
    n = own_count(v);
    t = own_element(v);
    for (i = 0; i < n; i++) own_clear(t, A_DATA(v) + i * A_SIZE(v));
    return 0;
}

/* an array of the Variants in n slots */
static vb_i4 x_make_array(vb_ptr a, vb_i4 n)
{
    vb_i4 bounds[2], i;
    vb_ptr v;
    bounds[0] = 0;
    bounds[1] = n - 1;
    if ((i = own_new_array(T_VAR, bounds, 1, &v)) != 0) return i;
    for (i = 0; i < n; i++) MOVE(A_DATA(v) + i * VB_VARIANT, a + i * VB_SLOT)
    P(a) = v;
    return 0;
}

/* t is the array that is expected */
static vb_i4 x_cast_array(vb_ptr a, vb_i4 t)
{
    return P(a) != 0 && own_element(P(a)) != own_slot(TYPE(t).element) ? VB_ERR_TYPE : 0;
}

/* an element of the array in a Variant, or an item of an object that is a Collection */
static vb_i4 own_find_element(vb_ptr a, vb_i4 n, vb_ptr *element, vb_i4 *t)
{
    vb_ptr p = vb_target(a), v;
    vb_i4 i, k = 0, e;
    if (!(VT(p) & 0x2000)) return VB_ERR_TYPE;
    v = VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8);
    if (v == 0 || A_DIMS(v) != n) return VB_ERR_SUBSCRIPT;
    for (i = 0; i < n; i++) {
        vb_ptr x = a + (n - i) * VB_SLOT;
        vb_u4 m;
        if ((e = own_conv_var(x, T_LONG)) != 0) return e;
        m = (vb_u4)I4(x) - (vb_u4)A_FIRST(v, i);
        I4(x) = 0;
        if (m >= (vb_u4)A_COUNT(v, i)) return VB_ERR_SUBSCRIPT;
        k = k * A_COUNT(v, i) + m;
    }
    *element = A_DATA(v) + k * A_SIZE(v);
    *t = own_element(v);
    return 0;
}

static vb_i4 x_late_index(vb_ptr a, vb_i4 n)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_ptr p;
    vb_i4 t, e;
    if (n == 1 && vb_collection(a, 7, 1)) return 0;
    if ((e = own_find_element(a, n, &p, &t)) != 0) return e;
    r[0] = r[1] = 0;
    if (t == T_VAR) {
        own_load_var((vb_ptr)r, p);
    } else {
        own_copy(t, p, (vb_ptr)r);
        x_conv((vb_ptr)r, t, T_VAR);
    }
    own_release_var(a);
    MOVE(a, (vb_ptr)r)
    return 0;
}

/* the value is in the last slot */
static vb_i4 x_late_store(vb_ptr a, vb_i4 n)
{
    vb_ptr p, v = a + n * VB_SLOT;
    vb_i4 t, e;
    if ((e = own_find_element(a, n - 1, &p, &t)) != 0) return e;
    if (t == T_VAR) {
        e = x_store_var(p, v);
    } else if ((e = own_conv_var(v, t)) == 0) {
        if (own_is_owned(t)) own_release(t, p);
        COPY_BYTES(p, v, own_size(t));
    }
    if (e == 0) own_release_var(a);
    return e;
}

/* For Each with an array or a Collection. The slot has the array and the next index, or an enumerator. The last one of the
   four slots locks the array of a variable */
static vb_i4 x_each_start(vb_ptr s, vb_ptr a)
{
    static const vb_i4 enumerator[4] = {0x20404, 0, 0xC0, 0x46000000};
    vb_ptr p = vb_target(a), o, r = 0;
    own_release_var(s);
    own_release_var(s + 2 * VB_SLOT);
    own_release(T_ARR, s + 3 * VB_SLOT);
    if (VT(p) & 0x2000) {
        if ((VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8)) == 0) return VB_ERR_LOOP;
        if (p == a) {
            MOVE(s, a)
        } else {
            I4(s) = VT(p) | 0x4000;
            P(s + 8) = VT(p) & 0x4000 ? P(p + 8) : p + 8;
        }
        if (VT(s) & 0x4000) LOCK_ARRAY(s + 3 * VB_SLOT, P(s + 8))
        I4(s + 8 + VB_WORD) = 0;
        return 0;
    }
    if ((VT(p) & 0xBFFF) != 9 && (VT(p) & 0xBFFF) != 13) return VB_ERR_TYPE;
    o = VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8);
    if (o == 0) return VB_ERR_OBJECT;
    if (P(o) != (vb_ptr)list_methods) {
        vb_i4 e = own_get_enumerator(o, &r);
        if (e != 0) return e;
    } else
    if (VB_METHOD(o, 11, (vb_ptr, vb_ptr))(o, (vb_ptr)&r) < 0) return VB_ERR_MEMORY;
    I4(s) = 13;
    I4(s + 4) = 0;
    P(s + 8) = r;
    I4(s + 2 * VB_SLOT) = 9;
    I4(s + 2 * VB_SLOT + 4) = 0;
    P(s + 2 * VB_SLOT + 8) = o;
    own_add_reference(o);
    own_release_var(a);
    return 0;
}

static vb_i4 x_each_next(vb_ptr s, vb_ptr a)
{
    vb_ptr v, item = s + VB_SLOT;
    vb_i4 i;
    if (!(VT(s) & 0x2000)) return VB_ERR_LOOP;
    v = P(s + 3 * VB_SLOT);
    if (v != 0) v--;
    else v = VT(s) & 0x4000 ? P(P(s + 8)) : P(s + 8);
    i = I4(s + 8 + VB_WORD);
    own_release_var(item);
    I4(a) = 0;
    if (i < own_count(v)) {
        vb_i4 t = own_element(v);
        if (t == T_VAR) {
            own_load_var(item, A_DATA(v) + i * A_SIZE(v));
        } else {
            I4(item) = I4(item + 4) = 0;
            own_copy(t, A_DATA(v) + i * A_SIZE(v), item);
            x_conv(item, t, T_VAR);
        }
        I4(s + 8 + VB_WORD) = i + 1;
        I4(a) = -1;
    }
    return 0;
}

static vb_ptr own_base(vb_ptr o);

/* one of them is the object that Attribute VB_Base of the other names */
static vb_i4 own_is_base(vb_ptr o, vb_ptr base)
{
    while (o != 0 && o != base) o = own_base(o);
    return o != 0;
}

static vb_i4 x_is_same(vb_ptr a)
{
    static const vb_i4 unknown[4] = {0, 0, 0xC0, 0x46000000};
    vb_ptr x = P(a), y = P(a + VB_SLOT), v = 0, w = 0;
    vb_i4 r = x == y;
    if (!r && x != 0 && y != 0) {
        VB_METHOD(x, 0, (vb_ptr, vb_ptr, vb_ptr))(x, (vb_ptr)unknown, (vb_ptr)&v);
        VB_METHOD(y, 0, (vb_ptr, vb_ptr, vb_ptr))(y, (vb_ptr)unknown, (vb_ptr)&w);
        r = v == w || (v != 0 && w != 0 && (own_is_base(v, w) || own_is_base(w, v)));
        own_release_reference(v);
        own_release_reference(w);
    }
    own_release_reference(x);
    own_release_reference(y);
    P(a + VB_SLOT) = 0;
    I4(a) = -r;
    return 0;
}

/* errors */
static void own_clear_error(void)
{
    if (vb_err.source != 0) f_SysFreeString(vb_err.source);
    if (vb_err.description != 0) f_SysFreeString(vb_err.description);
    if (vb_err.help_file != 0) f_SysFreeString(vb_err.help_file);
    own_zero((vb_ptr)&vb_err, sizeof(vb_err));
}

/* the statements of the program, not those of the library: position, line, column and file. The positions of all
   procedures follow each other */
VB_SHARE const vb_i4 *vb_places;

static const vb_i4 *own_find_place(void)
{
    static const vb_i4 none[4];
    const vb_i4 *s = vb_places;
    if (vb_fault < s[0]) return none;
    while (s[4] <= vb_fault) s += 4;
    return s;
}

/* Err after an error that nobody has handled */
static void own_set_error(vb_i4 e)
{
    if (!vb_err.raised) {
        own_clear_error();
        vb_err.number = e;
    }
}

/* the values of an expression, one character for each slot from a on */
static void own_drop(vb_ptr a, const char *kinds)
{
    for (; *kinds != 0; kinds++, a += VB_SLOT) {
        if (*kinds == 115) own_release(T_STR, a);
        else if (*kinds == 111) own_release(T_OBJ, a);
        else if (*kinds == 118) own_release_var(a);
        else if (*kinds == 97) own_release(T_ARR, a);
    }
}

/* a UDT is in the frame itself, or in memory of its own */
static void own_release_field(vb_i4 t, vb_ptr a);
static void own_release_value(vb_i4 t, vb_ptr a)
{
    if (t & 0x10000) own_release(t & 0xFFFF, a);
    else own_release_field(t, a);
}

/* the inner procedure of the program counts, which does not change until somebody handles the error */
VB_NORETURN static void own_raise(vb_i4 position, vb_i4 e)
{
    if (vb_fault == 0) vb_fault = position != 0 ? position : vb_site;
    for (;;) {
        vb_frame *f = vb_frames;
        const vb_plan *q = f->plan;
        const vb_state *s;
        const vb_i4 *v;
        vb_ptr a = (vb_ptr)f + q->size;
        if (f->position != 0 && q->states != 0) {
            for (s = q->states; s->kinds != 0 && s->position != (vb_i4)f->position; s++) { }
            if (s->kinds != 0) own_drop(a + q->first, s->kinds);
        }
        if (q->handles) {
            vb_handler *h = (vb_handler *)f;
            if (h->target != 0 && !h->handled) {
                h->error = e;
                own_jump(h->registers);
            }
        }
        vb_frames = f->previous;
        if (q->values != 0) {
            for (v = q->values; v[0] >= 0; v += 2) own_release_value(v[0], a + v[1]);
        }
    }
}

/* the statement with the position p */
static vb_i4 own_handle(const vb_i4 *s, vb_i4 p, vb_i4 e)
{
    if (!vb_err.raised) {
        own_clear_error();
        vb_err.number = e;
    }
    vb_err.raised = 0;
    vb_fault = 0;
    for (; s[2] >= 0 && s[2] <= p; s += 2) { }
    return s[0];
}

/* the values that this statement has kept until its end: its position, the type and the place */
static void own_release_kept(const vb_i4 *v, vb_i4 position, vb_ptr a)
{
    for (; v[0] >= 0; v += 3) {
        if (v[0] == position) own_release_value(v[1], a + v[2]);
    }
}

/* and the one that comes after it */
static vb_i4 own_next(const vb_i4 *s, vb_i4 p)
{
    for (; s[2] >= 0 && s[2] <= p; s += 2) { }
    return s[1];
}

static vb_i4 x_erl(vb_ptr a) { I4(a) = vb_err.line; return 0; }
static vb_i4 x_err_helpcontext(vb_ptr a) { I4(a) = vb_err.help_context; return 0; }
static vb_i4 x_err_helpfile(vb_ptr a) { P(a) = vb_copy(vb_err.help_file); return 0; }
static vb_i4 x_leterr_helpcontext(vb_ptr a) { vb_err.help_context = I4(a); return 0; }
static vb_i4 x_leterr_description(vb_ptr a) { MOVE_TEXT((vb_ptr)&vb_err.description, a) P(a) = 0; return 0; }
static vb_i4 x_leterr_source(vb_ptr a) { MOVE_TEXT((vb_ptr)&vb_err.source, a) P(a) = 0; return 0; }
static vb_i4 x_leterr_helpfile(vb_ptr a) { MOVE_TEXT((vb_ptr)&vb_err.help_file, a) P(a) = 0; return 0; }
static vb_i4 x_err_clear(vb_ptr a) { own_clear_error(); return 0; }
static vb_i4 x_err_number(vb_ptr a) { I4(a) = vb_err.number; return 0; }
static vb_i4 x_err_lastdllerror(vb_ptr a) { I4(a) = vb_dll_error; return 0; }
static vb_i4 x_err_source(vb_ptr a) { P(a) = vb_copy(vb_err.source); return 0; }
/* for the functions of the runtime */
static vb_i4 vb_error_number(void) { return vb_err.number; }
static void vb_copy_error(vb_ptr a) { vb_store_text(a, vb_err.description); }

/* functions with arguments in slots */
static vb_i4 x_skipnullvar(vb_ptr a)
{
    if (VT(a) == 1) I4(a) = 0;
    return 0;
}

static vb_i4 x_keepnullvar(vb_ptr a)
{
    if (VT(P(a + VB_SLOT)) == 1 || VT(P(a + 2 * VB_SLOT)) == 1) {
        own_release_var(a);
        I4(a) = 1;
    }
    return 0;
}

/* what VB6 refuses only when it runs */
static vb_i4 x_failvar(vb_ptr a) { return I4(a); }

/* On x GoTo and On x GoSub */
static vb_i4 x_checkjumpvar(vb_ptr a)
{
    return I4(a) < 0 || I4(a) > 255 ? 5 : 0;
}

/* the places to return to are the characters of a text */
static vb_i4 x_pushreturnvar(vb_ptr a)
{
    vb_ptr v = P(a), x = P(v);
    vb_i4 n = VB_SIZE(x);
    vb_ptr r = f_SysAllocStringByteLen(0, n + 2);
    if (r == 0) return VB_ERR_SPACE;
    if (n != 0) COPY_BYTES(r, x, n);
    VT(r + n) = (vb_u2)I4(a + VB_SLOT);
    if (x != 0) f_SysFreeString(x);
    P(v) = r;
    return 0;
}

static vb_i4 x_popreturnvar(vb_ptr a)
{
    vb_ptr v = P(a), x = P(v), r = 0;
    vb_i4 n = VB_SIZE(x);
    if (n == 0) return 3;
    if (n > 2) {
        r = f_SysAllocStringByteLen(x, n - 2);
        if (r == 0) return VB_ERR_SPACE;
    }
    I4(a) = VT(x + n - 2);
    P(v) = r;
    f_SysFreeString(x);
    return 0;
}

static vb_i4 x_iif(vb_ptr a)
{
    vb_ptr yes = a + VB_SLOT, no = yes + VB_SLOT;
    if (I4(a) != 0) {
        own_release_var(no);
        MOVE(a, yes)
    } else {
        own_release_var(yes);
        MOVE(a, no)
    }
    return 0;
}

static vb_i4 x_array(vb_ptr a)
{
    vb_ptr v = P(a);
    I4(a) = 0x200C;
    I4(a + 4) = 0;
    P(a + 8) = v;
    return 0;
}

static vb_i4 x_choose(vb_ptr a)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_ptr v = P(a + VB_SLOT);
    vb_r8 x = R8(a);
    vb_i4 n = A_COUNT(v, 0), i = x >= 1 && x < n + 1.0 ? vb_round(x) : 0;
    /* a cast from vb_r8 to a whole number is a call of a function that only the library of TCC has */
    if (i > x) i--;
    r[0] = 1;
    if (i > 0) own_load_var((vb_ptr)r, A_DATA(v) + (i - 1) * VB_VARIANT);
    own_release_array(v);
    P(a + VB_SLOT) = 0;
    MOVE(a, (vb_ptr)r)
    return 0;
}

static vb_i4 x_vartype(vb_ptr a)
{
    vb_i4 t = VT(vb_target(a)) & 0xBFFF;
    if (t == 9 || t == 13) {
        if (own_value(a) == 0) t = VT(a);
    }
    own_release_var(a);
    I4(a) = t;
    return 0;
}

#define X_TEST(name, condition) static vb_i4 x_##name(vb_ptr a) { vb_ptr v = vb_target(a); vb_i4 t = VT(v) & 0xBFFF, r = condition; own_release_var(a); I4(a) = -r; return 0; }
static vb_i4 own_is_no_array(vb_ptr v)
{
    vb_ptr a = VT(v) & 0x2000 ? VT(v) & 0x4000 ? P(P(v + 8)) : P(v + 8) : 1;
    return a == 0 || (a != 1 && own_count(a) == 0);
}
X_TEST(isnull, t == 1)
X_TEST(isempty, t == 0)
X_TEST(isarray, (t & 0x2000) != 0)
X_TEST(iserror, t == 10)
X_TEST(isobject, t == 9 || t == 13)
/* also a ParamArray without arguments */
X_TEST(ismissing, (t == 10 && I4(v + 8) == (vb_i4)0x80020004) || own_is_no_array(v))
X_TEST(ismissingvar, t == 10 && I4(v + 8) == (vb_i4)0x80020004)

static vb_i4 own_is_collection(vb_ptr o);
static void own_shape_collection(vb_ptr o);

static vb_i4 x_objptr(vb_ptr a)
{
    if (own_is_collection(P(a))) own_shape_collection(P(a));
    own_release_reference(P(a));
    return 0;
}

static vb_i4 own_bound_var(vb_ptr a, vb_i4 upper)
{
    vb_ptr p = vb_target(P(a)), v;
    vb_i4 n = I4(a + VB_SLOT);
    if (!(VT(p) & 0x2000)) return VB_ERR_TYPE;
    v = VT(p) & 0x4000 ? P(P(p + 8)) : P(p + 8);
    if (v == 0 || n < 1 || n > A_DIMS(v)) return VB_ERR_SUBSCRIPT;
    I4(a) = A_FIRST(v, A_DIMS(v) - n) + (upper ? A_COUNT(v, A_DIMS(v) - n) - 1 : 0);
    return 0;
}
static vb_i4 x_lboundvar(vb_ptr a) { return own_bound_var(a, 0); }
static vb_i4 x_uboundvar(vb_ptr a) { return own_bound_var(a, 1); }

/* an empty text has no first character */
static vb_i4 x_ascw(vb_ptr a)
{
    vb_ptr s = P(a);
    if (VB_SIZE(s) < 2) return VB_ERR_CALL;
    I4(a) = I2(s);
    f_SysFreeString(s);
    return 0;
}

/* bytes in a text */
static vb_i4 x_instrb(vb_ptr a)
{
    vb_ptr x = P(a + VB_SLOT), y = P(a + 2 * VB_SLOT);
    vb_i4 i = I4(a), n = VB_SIZE(x), m = VB_SIZE(y), j, r = 0;
    if (i < 1) return VB_ERR_CALL;
    if (n != 0 && m == 0) r = i <= n ? i : 0;
    for (i--; m != 0 && r == 0 && i <= n - m; i++) {
        for (j = 0; j < m && U1(x + i + j) == U1(y + j); j++) { }
        if (j == m) r = i + 1;
    }
    RELEASE_TEXT(a + VB_SLOT)
    RELEASE_TEXT(a + 2 * VB_SLOT)
    P(a + VB_SLOT) = P(a + 2 * VB_SLOT) = 0;
    I4(a) = r;
    return 0;
}

/* Mid(..) = and MidB(..) = with sizes in bytes */
static vb_i4 own_let_mid(vb_ptr a, vb_i4 size)
{
    vb_ptr s = P(P(a)), v = P(a + 3 * VB_SLOT);
    vb_i4 i = I4(a + VB_SLOT), m = I4(a + 2 * VB_SLOT), n = VB_SIZE(s) / size, k = VB_SIZE(v) / size;
    if (i < 1 || m < 0 || i > n) return VB_ERR_CALL;
    if (m > k) m = k;
    if (m > n - i + 1) m = n - i + 1;
    COPY_BYTES(s + (i - 1) * size, v, m * size);
    if (v != 0) f_SysFreeString(v);
    P(a + 3 * VB_SLOT) = 0;
    return 0;
}
static vb_i4 x_letmid(vb_ptr a) { return own_let_mid(a, 2); }
static vb_i4 x_letmidb(vb_ptr a) { return own_let_mid(a, 1); }

/* LSet and RSet */
static vb_i4 own_let_side(vb_ptr a, vb_i4 right)
{
    vb_ptr s = P(P(a)), v = P(a + VB_SLOT);
    vb_i4 n = VB_SIZE(s) >> 1, m = VB_SIZE(v) >> 1, i;
    if (m > n) m = n;
    for (i = 0; i < n; i++) {
        vb_i4 j = right ? i - (n - m) : i;
        VT(s + i * 2) = j >= 0 && j < m ? VT(v + j * 2) : ' ';
    }
    if (v != 0) f_SysFreeString(v);
    P(a + VB_SLOT) = 0;
    return 0;
}
static vb_i4 x_letlset(vb_ptr a) { return own_let_side(a, 0); }
static vb_i4 x_letrset(vb_ptr a) { return own_let_side(a, 1); }

/* Collection. The items are in a list, the ones with a key are also in a table by the key without its case. Up to flag the
   fields are where VB6 has them, because there is code that reads them for the keys, after ObjPtr */
typedef struct vb_item {
    vb_i4 value[VB_VARIANT / 4];
    vb_ptr key;
    struct vb_item *previous;
    struct vb_item *next;
#if VB_WORD == 4
    vb_i4 unknown;
#endif
    struct vb_item *parent;
    struct vb_item *right;
    struct vb_item *left;
    vb_i4 flag;
    struct vb_item *same;
    vb_ptr folded;
    vb_u4 hash;
} vb_item;

typedef struct vb_enum {
    void **methods;
    vb_i4 references;
    struct vb_list *list;
    vb_item *item;
    struct vb_enum *next;
} vb_enum;

/* up to unused as in VB6. The keys are in a tree only after ObjPtr, has_tree says that it is up to date */
typedef struct vb_list {
    void **methods;
    void *interfaces[2];
    vb_i4 references;
    vb_i4 count;
    vb_ptr unknown;
    vb_item *first;
    vb_item *last;
    vb_ptr unknown2;
    vb_item *root;
    vb_item *end;
    vb_ptr unused;
    vb_i4 has_tree;
    /* the item that was found by its number, because the next one is needed mostly after it */
    vb_item *near_item;
    vb_i4 near_number;
    vb_item **table;
    vb_i4 table_size;
    vb_enum *enums;
} vb_list;

#define ERR(n) ((vb_i4)(0x800A0000u | (n)))
static const vb_i4 id_unknown[4] = {0, 0, 0xC0, 0x46000000};
static const vb_i4 id_dispatch[4] = {0x20400, 0, 0xC0, 0x46000000};
static const vb_i4 id_enum[4] = {0x20404, 0, 0xC0, 0x46000000};
/* the interface _Collection of VB6 */
static const vb_i4 id_collection[4] = {(vb_i4)0xA4C46780, 0x101B499F, (vb_i4)0xAA0078BB, (vb_i4)0xBB3C3800};

static vb_i4 own_same_id(vb_ptr x, const vb_i4 *y)
{
    return I4(x) == y[0] && I4(x + 4) == y[1] && I4(x + 8) == y[2] && I4(x + 12) == y[3];
}

static vb_ptr own_fold(vb_ptr s)
{
    vb_i4 n = VB_SIZE(s) >> 1;
    vb_ptr r = f_SysAllocStringByteLen(0, n * 2);
    if (r != 0 && n > 0) f_LCMapStringW(VB_LOCALE, 0x200, s, n, r, n);
    return r;
}

static vb_u4 own_hash(vb_ptr s)
{
    vb_u4 h = 5381;
    vb_i4 i, n = VB_SIZE(s) >> 1;
    for (i = 0; i < n; i++) h = h * 33 + VT(s + i * 2);
    return h;
}

static vb_item *own_find_key(vb_list *l, vb_ptr folded)
{
    vb_u4 h = own_hash(folded);
    vb_item *i;
    if (l->table == 0) return 0;
    for (i = l->table[h & (l->table_size - 1)]; i != 0; i = i->same) {
        if (i->hash == h && vb_same(i->folded, folded)) return i;
    }
    return 0;
}

static vb_i4 own_add_key(vb_list *l, vb_item *x)
{
    vb_item *i;
    if (l->table == 0 || l->count >= l->table_size) {
        vb_i4 n = l->table_size == 0 ? 16 : l->table_size * 4;
        vb_item **t = (vb_item **)NEW(n * VB_WORD);
        if (t == 0) return 0;
        for (i = l->first; i != 0; i = i->next) {
            if (i->folded != 0 && i != x) {
                i->same = t[i->hash & (n - 1)];
                t[i->hash & (n - 1)] = i;
            }
        }
        if (l->table != 0) FREE((vb_ptr)l->table);
        l->table = t;
        l->table_size = n;
    }
    x->same = l->table[x->hash & (l->table_size - 1)];
    l->table[x->hash & (l->table_size - 1)] = x;
    return 1;
}

/* the tree of the keys, in the order of StrComp without the case. It ends at an item that is not in the list */
VB_SHARE vb_item own_tree_end;

static vb_i4 own_compare_keys(vb_item *x, vb_item *y)
{
    return f_CompareStringW(VB_LOCALE, 0x30001, x->folded, VB_SIZE(x->folded) >> 1, y->folded, VB_SIZE(y->folded) >> 1) - 2;
}

static void own_add_leaf(vb_list *l, vb_item *x)
{
    vb_item **place = &l->root, *parent = l->end;
    vb_i4 depth = 0;
    x->left = x->right = l->end;
    while (*place != l->end) {
        parent = *place;
        place = own_compare_keys(x, parent) < 0 ? &parent->left : &parent->right;
        depth++;
    }
    x->parent = parent;
    *place = x;
    /* keys in order make a list of the tree, it is made again when it is needed */
    if (depth > 48) l->has_tree = 0;
}

static void own_replace_leaf(vb_list *l, vb_item *x, vb_item *y)
{
    if (x->parent == l->end) l->root = y;
    else if (x->parent->left == x) x->parent->left = y;
    else x->parent->right = y;
    if (y != l->end) y->parent = x->parent;
}

static void own_remove_leaf(vb_list *l, vb_item *x)
{
    vb_item *y;
    if (x->left == l->end) {
        own_replace_leaf(l, x, x->right);
    } else if (x->right == l->end) {
        own_replace_leaf(l, x, x->left);
    } else {
        for (y = x->right; y->left != l->end; y = y->left) { }
        if (y->parent != x) {
            own_replace_leaf(l, y, y->right);
            y->right = x->right;
            y->right->parent = y;
        }
        own_replace_leaf(l, x, y);
        y->left = x->left;
        y->left->parent = y;
    }
}

/* n sorted items, linked through right */
static vb_item *own_make_tree(vb_list *l, vb_item **next, vb_i4 n, vb_item *parent)
{
    vb_item *x, *left;
    if (n == 0) return l->end;
    left = own_make_tree(l, next, n / 2, l->end);
    x = *next;
    *next = x->right;
    x->parent = parent;
    x->left = left;
    if (left != l->end) left->parent = x;
    x->right = own_make_tree(l, next, n - n / 2 - 1, x);
    return x;
}

/* merges sorted lists of 1, 2, 4... items */
static void own_make_keys(vb_list *l)
{
    vb_item *parts[32], *x, *y, *first, **last;
    vb_i4 i, n = 0;
    for (i = 0; i < 32; i++) parts[i] = 0;
    for (x = l->first; ; x = x->next) {
        y = 0;
        if (x != 0) {
            if (x->folded == 0) continue;
            y = x;
            y->right = 0;
            n++;
        }
        for (i = 0; i < 32; i++) {
            if (parts[i] == 0) {
                if (x == 0) continue;
                parts[i] = y;
                break;
            }
            first = 0;
            last = &first;
            while (parts[i] != 0 && y != 0) {
                vb_item **from = own_compare_keys(y, parts[i]) < 0 ? &y : &parts[i];
                *last = *from;
                last = &(*from)->right;
                *from = *last;
            }
            *last = y != 0 ? y : parts[i];
            parts[i] = 0;
            y = first;
        }
        if (x == 0) break;
    }
    l->root = own_make_tree(l, &y, n, l->end);
    l->has_tree = 1;
}

/* by the key or the number in a Variant */
static vb_i4 own_find_item(vb_list *l, vb_ptr v, vb_item **r)
{
    VB_ALIGN vb_i4 w[VB_VARIANT / 4];
    vb_i4 n, k, e;
    vb_item *i;
    v = vb_target(v);
    if (VT(v) == 8 || VT(v) == 0x4008) {
        vb_ptr s = own_fold(VT(v) == 8 ? P(v + 8) : P(P(v + 8)));
        *r = own_find_key(l, s);
        f_SysFreeString(s);
        return *r == 0 ? ERR(VB_ERR_CALL) : 0;
    }
    if (VT(v) == 3) {
        n = I4(v + 8);
    } else {
        w[0] = 0;
        own_load_var((vb_ptr)w, v);
        if (VT(w) == 9 || VT(w) == 13) {
            /* the default member of the object */
            if ((e = own_value((vb_ptr)w)) == 0) e = own_find_item(l, (vb_ptr)w, r);
            else e = ERR(e);
            own_release_var((vb_ptr)w);
            return e;
        }
        if (own_conv_var((vb_ptr)w, T_LONG) != 0) {
            own_release_var((vb_ptr)w);
            return ERR(VB_ERR_TYPE);
        }
        n = w[0];
    }
    if (n < 1 || n > l->count) return ERR(VB_ERR_SUBSCRIPT);
    i = l->first;
    k = 1;
    if (l->near_item != 0 && n >= l->near_number - (l->near_number >> 1)) {
        i = l->near_item;
        k = l->near_number;
    }
    if (l->count - n < (n > k ? n - k : k - n)) {
        i = l->last;
        k = l->count;
    }
    for (; k < n; k++) i = i->next;
    for (; k > n; k--) i = i->previous;
    l->near_item = i;
    l->near_number = n;
    *r = i;
    return 0;
}

static vb_i4 own_is_missing(vb_ptr v)
{
    v = vb_target(v);
    return VT(v) == 10 && I4(v + 8) == (vb_i4)0x80020004;
}

static void own_delete_item(vb_list *l, vb_item *x)
{
    vb_enum *e;
    if (x->folded != 0) {
        vb_item **i = &l->table[x->hash & (l->table_size - 1)];
        while (*i != x) i = &(*i)->same;
        *i = x->same;
        if (l->has_tree) own_remove_leaf(l, x);
    }
    if (x->previous != 0) x->previous->next = x->next; else l->first = x->next;
    if (x->next != 0) x->next->previous = x->previous; else l->last = x->previous;
    for (e = l->enums; e != 0; e = e->next) if (e->item == x) e->item = x->next;
    l->near_item = 0;
    l->count--;
    if (x->key != 0) f_SysFreeString(x->key);
    if (x->folded != 0) f_SysFreeString(x->folded);
    own_release_var((vb_ptr)x->value);
    FREE((vb_ptr)x);
}

static vb_i4 VB_CALL list_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    *r = 0;
    if (!own_same_id(id, id_unknown) && !own_same_id(id, id_dispatch) && !own_same_id(id, id_collection)) return (vb_i4)0x80004002;
    *r = self;
    ((vb_list *)self)->references++;
    return 0;
}

static vb_i4 VB_CALL list_add_reference(vb_ptr self)
{
    return ++((vb_list *)self)->references;
}

static vb_i4 VB_CALL list_release(vb_ptr self)
{
    vb_list *l = (vb_list *)self;
    if (--l->references > 0) return l->references;
    /* an item can lead back to this list */
    l->references = 1;
    while (l->first != 0) own_delete_item(l, l->first);
    if (l->table != 0) FREE((vb_ptr)l->table);
    FREE(self);
    return 0;
}

static vb_i4 VB_CALL list_info_count(vb_ptr self, vb_i4 *r)
{
    *r = 0;
    return 0;
}

static vb_i4 VB_CALL list_info(vb_ptr self, vb_i4 n, vb_i4 locale, vb_ptr *r)
{
    *r = 0;
    return (vb_i4)0x8002000B;
}

static vb_i4 VB_CALL list_item(vb_ptr self, vb_ptr index, vb_ptr r)
{
    vb_item *i;
    vb_i4 e = own_find_item((vb_list *)self, index, &i);
    if (e == 0) own_load_var(r, (vb_ptr)i->value);
    return e;
}

static vb_i4 VB_CALL list_add(vb_ptr self, vb_ptr item, vb_ptr key, vb_ptr before, vb_ptr after)
{
    vb_list *l = (vb_list *)self;
    vb_item *x, *place = 0;
    vb_i4 e, last = 1;
    vb_ptr s = 0, folded = 0;
    if (!own_is_missing(before)) {
        if (!own_is_missing(after)) return ERR(VB_ERR_CALL);
        if ((e = own_find_item(l, before, &place)) != 0) return e;
        last = 0;
    } else if (!own_is_missing(after)) {
        if ((e = own_find_item(l, after, &place)) != 0) return e;
        place = place->next;
        last = place == 0;
    }
    if (!own_is_missing(key)) {
        key = vb_target(key);
        if ((VT(key) & 0xBFFF) == 9 || (VT(key) & 0xBFFF) == 13) {
            VB_ALIGN vb_i4 w[VB_VARIANT / 4];
            own_load_var((vb_ptr)w, key);
            if ((e = own_value((vb_ptr)w)) != 0) e = ERR(e);
            else if (VT(w) != 8) e = ERR(VB_ERR_TYPE);
            else e = list_add(self, item, (vb_ptr)w, before, after);
            own_release_var((vb_ptr)w);
            return e;
        }
        if (VT(key) != 8 && VT(key) != 0x4008) return ERR(VB_ERR_TYPE);
        s = VT(key) == 8 ? P(key + 8) : P(P(key + 8));
        folded = own_fold(s);
        if (own_find_key(l, folded) != 0) {
            f_SysFreeString(folded);
            return ERR(457);
        }
    }
    x = (vb_item *)NEW(sizeof(vb_item));
    if (x == 0) return (vb_i4)0x8007000E;
    own_load_var((vb_ptr)x->value, item);
    x->next = last ? 0 : place;
    x->previous = last ? l->last : place->previous;
    if (x->previous != 0) x->previous->next = x; else l->first = x;
    if (x->next != 0) x->next->previous = x; else l->last = x;
    if (!last) l->near_item = 0;
    l->count++;
    if (folded != 0) {
        x->key = vb_copy(s);
        x->folded = folded;
        x->hash = own_hash(folded);
        own_add_key(l, x);
        if (l->has_tree) own_add_leaf(l, x);
    }
    return 0;
}

static vb_i4 VB_CALL list_count(vb_ptr self, vb_i4 *r)
{
    *r = ((vb_list *)self)->count;
    return 0;
}

static vb_i4 VB_CALL list_remove(vb_ptr self, vb_ptr index)
{
    vb_item *i;
    vb_i4 e = own_find_item((vb_list *)self, index, &i);
    if (e == 0) own_delete_item((vb_list *)self, i);
    return e;
}

/* the enumerator for For Each */
static vb_i4 VB_CALL enum_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    *r = 0;
    if (!own_same_id(id, id_unknown) && !own_same_id(id, id_enum)) return (vb_i4)0x80004002;
    *r = self;
    ((vb_enum *)self)->references++;
    return 0;
}

static vb_i4 VB_CALL enum_add_reference(vb_ptr self)
{
    return ++((vb_enum *)self)->references;
}

static vb_i4 VB_CALL enum_release(vb_ptr self)
{
    vb_enum *e = (vb_enum *)self, **p;
    if (--e->references > 0) return e->references;
    for (p = &e->list->enums; *p != e; p = &(*p)->next) { }
    *p = e->next;
    list_release((vb_ptr)e->list);
    FREE(self);
    return 0;
}

static vb_i4 VB_CALL enum_next(vb_ptr self, vb_i4 n, vb_ptr r, vb_i4 *fetched)
{
    vb_enum *e = (vb_enum *)self;
    vb_i4 i = 0;
    for (; i < n && e->item != 0; i++, r += VB_VARIANT) {
        own_load_var(r, (vb_ptr)e->item->value);
        e->item = e->item->next;
    }
    if (fetched != 0) *fetched = i;
    return i < n;
}

static vb_i4 VB_CALL enum_skip(vb_ptr self, vb_i4 n)
{
    vb_enum *e = (vb_enum *)self;
    for (; n > 0 && e->item != 0; n--) e->item = e->item->next;
    return n > 0;
}

static vb_i4 VB_CALL enum_reset(vb_ptr self)
{
    ((vb_enum *)self)->item = ((vb_enum *)self)->list->first;
    return 0;
}

static vb_i4 VB_CALL enum_clone(vb_ptr self, vb_ptr *r);
#ifdef VB_PART
extern void *enum_methods[7];
#else
VB_SHARE void *enum_methods[7] = {(void *)enum_query, (void *)enum_add_reference, (void *)enum_release, (void *)enum_next, (void *)enum_skip, (void *)enum_reset, (void *)enum_clone};
#endif

static vb_i4 VB_CALL list_enum(vb_ptr self, vb_ptr *r)
{
    vb_list *l = (vb_list *)self;
    vb_enum *e = (vb_enum *)NEW(sizeof(vb_enum));
    *r = (vb_ptr)e;
    if (e == 0) return (vb_i4)0x8007000E;
    e->methods = enum_methods;
    e->references = 1;
    e->list = l;
    e->item = l->first;
    e->next = l->enums;
    l->enums = e;
    l->references++;
    return 0;
}

static vb_i4 VB_CALL enum_clone(vb_ptr self, vb_ptr *r)
{
    vb_i4 e = list_enum((vb_ptr)((vb_enum *)self)->list, r);
    if (e == 0) ((vb_enum *)*r)->item = ((vb_enum *)self)->item;
    return e;
}

/* calls by name. The numbers of the members are those of VB6 */
static vb_i4 own_same_name(vb_ptr s, const char *name)
{
    for (; *name != 0; name++, s += 2) if ((VT(s) | 32) != (*name | 32)) return 0;
    return VT(s) == 0;
}

static vb_i4 VB_CALL list_find_names(vb_ptr self, vb_ptr id, vb_ptr *names, vb_i4 n, vb_i4 locale, vb_i4 *r)
{
    static const char *members[] = {"Item", "Add", "Count", "Remove", "_NewEnum"};
    static const char *params[] = {"Item", "Key", "Before", "After"};
    vb_i4 i, j, e = 0;
    for (i = 0; i < n; i++) r[i] = -1;
    for (j = 0; j < 5; j++) if (own_same_name(names[0], members[j])) r[0] = j == 4 ? -4 : j;
    if (r[0] == -1) e = (vb_i4)0x80020006;
    for (i = 1; i < n; i++) {
        if (r[0] == 1) {
            for (j = 0; j < 4; j++) if (own_same_name(names[i], params[j])) r[i] = j;
        } else if (own_same_name(names[i], "Index")) {
            r[i] = 0;
        }
        if (r[i] == -1) e = (vb_i4)0x80020006;
    }
    return e;
}

static vb_i4 VB_CALL list_invoke(vb_ptr self, vb_i4 member, vb_ptr id, vb_i4 locale, vb_i4 flags, vb_params *p, vb_ptr r, vb_ptr info, vb_i4 *bad)
{
    static VB_ALIGN vb_i4 missing[VB_VARIANT / 4] = {10, 0, (vb_i4)0x80020004, 0};
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    vb_ptr arg[4];
    vb_i4 i, n, e = 0;
    /* no member can be assigned */
    if ((flags & 12) != 0) return (vb_i4)0x80020003;
    for (i = 0; i < 4; i++) arg[i] = (vb_ptr)missing;
    n = p->count - p->named_count;
    if (n > 4) return (vb_i4)0x8002000E;
    for (i = 0; i < n; i++) arg[i] = p->args + (p->count - 1 - i) * VB_VARIANT;
    for (i = 0; i < p->named_count; i++) {
        vb_i4 k = I4(p->named + i * 4);
        if (k < 0 || k > 3) return (vb_i4)0x80020004;
        arg[k] = p->args + i * VB_VARIANT;
    }
    v[0] = v[1] = v[2] = v[3] = 0;
    switch (member) {
    case 0:
        if (p->count == 0) return (vb_i4)0x8002000F;
        if (p->count > 1) return (vb_i4)0x8002000E;
        e = list_item(self, arg[0], (vb_ptr)v);
        break;
    case 1:
        if (own_is_missing(arg[0])) return (vb_i4)0x8002000F;
        e = list_add(self, arg[0], arg[1], arg[2], arg[3]);
        break;
    case 2:
        if (p->count != 0) return (vb_i4)0x8002000E;
        v[0] = 3;
        list_count(self, v + 2);
        break;
    case 3:
        if (p->count != 1) return (vb_i4)(p->count == 0 ? 0x8002000F : 0x8002000E);
        e = list_remove(self, arg[0]);
        break;
    case -4:
        e = list_enum(self, (vb_ptr *)(v + 2));
        if (e == 0) v[0] = 13;
        break;
    default:
        return (vb_i4)0x80020003;
    }
    if (e < 0) {
        /* EXCEPINFO with the number of the error */
        if (info == 0) return e;
        own_zero(info, sizeof(vb_exception));
        ((vb_exception *)info)->result = e;
        return (vb_i4)0x80020009;
    }
    if (r != 0) MOVE(r, (vb_ptr)v) else own_release_var((vb_ptr)v);
    return 0;
}

#ifdef VB_PART
extern void *list_methods[12];
#else
VB_SHARE void *list_methods[12] = {(void *)list_query, (void *)list_add_reference, (void *)list_release, (void *)list_info_count, (void *)list_info, (void *)list_find_names, (void *)list_invoke, (void *)list_item, (void *)list_add, (void *)list_count, (void *)list_remove, (void *)list_enum};
#endif

static vb_i4 x_new_collection(vb_ptr a)
{
    vb_list *l = (vb_list *)NEW(sizeof(vb_list));
    if (l == 0) return VB_ERR_MEMORY;
    l->methods = list_methods;
    l->references = 1;
    l->root = l->end = &own_tree_end;
    P(a) = (vb_ptr)l;
    return 0;
}

/* for a variable As New Collection, whose address is in the slot */
static vb_i4 x_ensure_collection(vb_ptr a)
{
    return P(P(a)) == 0 ? x_new_collection(P(a)) : 0;
}

static vb_i4 own_is_collection(vb_ptr o)
{
    return -(o != 0 && P(o) == (vb_ptr)list_methods);
}

/* for code that reads the keys of a Collection of VB6 */
static void own_shape_collection(vb_ptr o)
{
    if (!((vb_list *)o)->has_tree) own_make_keys((vb_list *)o);
}

/* the Collection of a VB6 program that uses a DLL has the same methods in the same order */
static vb_i4 own_as_collection(vb_ptr o, vb_ptr *r)
{
    return VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, (vb_ptr)id_collection, (vb_ptr)r);
}

/* only a Collection is known here */
static vb_i4 x_cast_collection(vb_ptr a)
{
    vb_ptr r = 0;
    if (P(a) == 0 || own_is_collection(P(a))) return 0;
    if (own_as_collection(P(a), &r) < 0) return VB_ERR_TYPE;
    own_release_reference(P(a));
    P(a) = r;
    return 0;
}

/* a call that vb_collection could not finish, so it gives the error */
static vb_i4 x_collection(vb_ptr a, vb_i4 member, vb_i4 n)
{
    static VB_ALIGN vb_i4 missing[VB_VARIANT / 4] = {10, 0, (vb_i4)0x80020004, 0};
    vb_ptr v = vb_target(a), o, f, arg[5];
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 i, e;
    if ((VT(v) & 0xBFFF) != 9) return VB_ERR_OBJECT;
    o = VT(v) & 0x4000 ? P(P(v + 8)) : P(v + 8);
    if (o == 0) return VB_ERR_NOTHING;
    f = o;
    if (!own_is_collection(o) && own_as_collection(o, &f) < 0) return VB_ERR_MEMBER;
    for (i = 1; i < 5; i++) arg[i] = i <= n ? vb_target(a + i * VB_SLOT) : (vb_ptr)missing;
    r[0] = 0;
    switch (member) {
    case 7:
        e = VB_METHOD(f, 7, (vb_ptr, vb_ptr, vb_ptr))(f, arg[1], (vb_ptr)r);
        break;
    case 8:
        e = VB_METHOD(f, 8, (vb_ptr, vb_ptr, vb_ptr, vb_ptr, vb_ptr))(f, arg[1], arg[2], arg[3], arg[4]);
        break;
    case 9:
        r[0] = 3;
        e = VB_METHOD(f, 9, (vb_ptr, vb_ptr))(f, (vb_ptr)(r + 2));
        break;
    default:
        e = VB_METHOD(f, 10, (vb_ptr, vb_ptr))(f, arg[1]);
    }
    if (f != o) own_release_reference(f);
    if (e < 0) return own_error(e);
    for (i = n; i >= 0; i--) own_release_var(a + i * VB_SLOT);
    MOVE(a, (vb_ptr)r)
    return 0;
}

/* the name of a class of the program, 0 for other objects */
static vb_ptr own_get_class_name(vb_ptr o);
static vb_ptr own_get_collection_name(void);
static vb_ptr own_unview(vb_ptr o);

/* TypeName of an object from its type information */
static void vb_class_name(vb_ptr o, vb_ptr variable)
{
    static const vb_i4 provide[4] = {(vb_i4)0xB196B283, 0x101ABAB4, (vb_i4)0xAA009CB6, 0x71D3400};
    static const struct { vb_i4 n; vb_u2 s[8]; } unknown = {14, {85, 110, 107, 110, 111, 119, 110, 0}}, object = {12, {79, 98, 106, 101, 99, 116, 0, 0}};
    vb_ptr p = 0, d, info = 0, name = own_get_class_name(own_unview(o));
    if (name != 0) {
        vb_store_text(variable, name);
        return;
    }
    if (VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, (vb_ptr)id_dispatch, (vb_ptr)&p) < 0 || p == 0) {
        vb_store_text(variable, (vb_ptr)unknown.s);
        return;
    }
    if ((name = own_get_class_name(own_unview(p))) != 0) {
        /* o is a part of an object of the program */
        vb_store_text(variable, name);
        own_release_reference(p);
        return;
    }
    vb_store_text(variable, (vb_ptr)object.s);
    d = p;
    p = 0;
    if (VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, (vb_ptr)provide, (vb_ptr)&p) >= 0 && p != 0) {
        VB_METHOD(p, 3, (vb_ptr, vb_ptr))(p, (vb_ptr)&info);
        own_release_reference(p);
    }
    if (info == 0) VB_METHOD(d, 4, (vb_ptr, vb_i4, vb_i4, vb_ptr))(d, 0, VB_LOCALE, (vb_ptr)&info);
    own_release_reference(d);
    if (info != 0) {
        VB_METHOD(info, 12, (vb_ptr, vb_i4, vb_ptr, vb_ptr, vb_ptr, vb_ptr))(info, -1, (vb_ptr)&name, 0, 0, 0);
        own_release_reference(info);
        if (VB_SIZE(name) != 0) {
            if (VT(name) == 95 && VB_SIZE(name) > 2) {
                p = f_SysAllocStringByteLen(name + 2, I4(name - 4) - 2);
                f_SysFreeString(name);
                name = p;
            }
            vb_store_text(variable, name);
        }
        if (name != 0) f_SysFreeString(name);
    } else if (own_as_collection(o, &p) == 0) {
        /* of another program made with VeryBasic */
        vb_store_text(variable, own_get_collection_name());
        own_release_reference(p);
    }
}

/* the same for an object in a Variant, 0 if it has none */
static vb_i4 vb_variant_class(vb_ptr a, vb_ptr variable)
{
    static const struct { vb_i4 n; vb_u2 s[8]; } nothing = {14, {78, 111, 116, 104, 105, 110, 103, 0}};
    vb_ptr o;
    a = vb_target(a);
    if (VT(a) == 36 && VB_INFO(P(a + 8 + VB_WORD))->table == vb_record_table) {
        vb_store_text(variable, TYPE(VB_INFO(P(a + 8 + VB_WORD))->type).names[0]);
        return 1;
    }
    if ((VT(a) & 0xBFFF) != 9 && (VT(a) & 0xBFFF) != 13) return 0;
    o = VT(a) & 0x4000 ? P(P(a + 8)) : P(a + 8);
    if (o == 0) vb_store_text(variable, (vb_ptr)nothing.s);
    else vb_class_name(o, variable);
    return 1;
}

/* an array of String without elements */
static void vb_no_texts(vb_ptr a)
{
    static const vb_i4 bounds[2] = {0, -1};
    vb_ptr v = 0;
    own_new_array(T_STR, bounds, 1, &v);
    I4(a) = 0x2008;
    P(a + 8) = v;
}

/* for mdOwnMemory.bas: the number of types, or a part of one */
VB_SHARE vb_i4 vb_type_count;
static vb_i4 vb_type_part(vb_i4 t, vb_i4 part, vb_i4 index)
{
    if (t == 0) return vb_type_count;
    switch (part) {
    case 1: return TYPE(t).kind;
    case 2: return TYPE(t).size;
    case 3: return TYPE(t).element;
    case 4: return TYPE(t).count;
    }
    return TYPE(t).list[index];
}

static vb_i4 vb_new_array(vb_i4 t, vb_ptr bounds, vb_i4 dims, vb_ptr r)
{
    return own_new_array(t, (const vb_i4 *)bounds, dims, (vb_ptr *)r);
}

static void vb_clear_array(vb_i4 t, vb_ptr variable)
{
    own_release(t, variable);
}

/* the address of a function that gives back its argument */
static vb_ptr VB_CALL own_return(vb_ptr x) { return x; }
static vb_ptr vb_identity(void) { return (vb_ptr)own_return; }

/* the module of the program. For a DLL it is not the one that has started the process */
static vb_ptr vb_instance(void)
{
#ifdef VB_LIBRARY
    vb_ptr info[7];
    f_VirtualQuery((vb_ptr)own_return, (vb_ptr)info, sizeof(info));
    return info[1];
#else
    return f_GetModuleHandleW(0);
#endif
}

/* the start of the program */
#define VB_FIND(dll, type, name, params) f_##name = (type (VB_CALL *)params)own_get(#dll, #name);
#define VB_FIND_C(dll, type, name, params) f_##name = (type (VB_CDECL *)params)own_get(#dll, #name);
static vb_ptr own_get(const char *library, const char *name)
{
    return GetProcAddress(LoadLibraryA(library), name);
}

#ifdef VB_TRACE
/* writes where an access violation is, as distances from own_crash, and what looks like return addresses */
static vb_i4 VB_CALL own_crash(vb_ptr x)
{
    vb_ptr context = P(x + VB_WORD), at, sp, i;
    vb_i4 n = 0;
    if (I4(P(x)) != (vb_i4)0xC0000005) return 0;
    at = P(context + (VB_WORD == 8 ? 0xF8 : 0xB8));
    sp = P(context + (VB_WORD == 8 ? 0x98 : 0xC4));
    own_trace(1000000001, (vb_i4)(at - (vb_ptr)own_crash) + 0x40000000);
    for (i = 0; i < 400 && n < 40; i++) {
        vb_ptr v = P(sp + i * VB_WORD);
        if (v > (vb_ptr)own_crash - 0x300000 && v < (vb_ptr)own_crash + 0x300000) {
            own_trace(1000000002, (vb_i4)(v - (vb_ptr)own_crash) + 0x40000000);
            n++;
        }
    }
    f_ExitProcess(99);
    return 0;
}
#endif

/* for the current thread */
static void own_start_thread(void)
{
    vb_ptr info[7];
    vb_thread = f_GetCurrentThreadId();
    f_VirtualQuery((vb_ptr)&info, (vb_ptr)info, sizeof(info));
    vb_limit = info[1] + 0x10000;
}

static void own_start(void)
{
    VB_IMPORTS(VB_FIND, VB_FIND_C)
#ifdef VB_TRACE
    ((vb_ptr (VB_CALL *)(vb_i4, vb_ptr))own_get("kernel32", "AddVectoredExceptionHandler"))(1, (vb_ptr)own_crash);
#endif
    own_heap = f_GetProcessHeap();
#ifndef VB_APARTMENT
    own_start_thread();
#endif
#ifndef VB_LIBRARY
    f_OleInitialize(0);
#endif
}
