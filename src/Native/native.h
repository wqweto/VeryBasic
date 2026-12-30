/* What the C code of a program needs. All differences between the compilers are here. No other headers and no
   C library are used */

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
extern const char vb_compiler[];
const char vb_compiler[] = "@compiler:" VB_COMPILER;
#define VB_NEXT -1
#define VB_ERR_OVERFLOW 6
#define VB_ERR_SUBSCRIPT 9
#define VB_ERR_ZERO 11
#define VB_ERR_CALL 5
#define VB_ERR_SPACE 14
#define VB_ERR_RESUME 20
#define VB_ERR_STACK 28
#define VB_ERR_NOTHING 91
/* not an error, the program ends */
#define VB_END 9998

/* memory */
#define U1(a) (*(vb_u1 *)(a))
#define I2(a) (*(vb_i2 *)(a))
#define I4(a) (*(vb_i4 *)(a))
#define I8(a) (*(vb_i8 *)(a))
#define R4(a) (*(vb_r4 *)(a))
#define R8(a) (*(vb_r8 *)(a))
#define P(a) (*(vb_ptr *)(a))
/* the VM counts slots by their address divided by 4 */
#define VB_TOP(a) ((vb_ptr)((vb_uptr)(a) >> 2))
/* the descriptor of an array. Its dimensions start with the last one */
#define A_DIMS(v) VT(v)
#define A_FLAGS(v) VT((v) + 2)
#define A_SIZE(v) I4((v) + 4)
#define A_LOCKS(v) I4((v) + 8)
#define A_DATA(v) P((v) + 8 + VB_WORD)
#define A_COUNT(v, i) I4((v) + 8 + 2 * VB_WORD + 8 * (i))
#define A_FIRST(v, i) I4((v) + 12 + 2 * VB_WORD + 8 * (i))

/* functions and data of the VM, the last ones are for the VM and filled by vb_start. The order is known to mdVm.bas */
typedef struct {
    vb_i4 (VB_CALL *execute)(vb_i4 pos, vb_ptr top, vb_ptr base);
    vb_i4 (VB_CALL *calculate)(vb_i4 family, vb_i4 type, vb_ptr left, vb_ptr right);
    vb_i4 (VB_CALL *convert)(vb_i4 from, vb_i4 to, vb_ptr top);
    void (VB_CALL *release)(vb_i4 type, vb_ptr top);
    vb_ptr (VB_CALL *allocate)(vb_i4 type);
    void (VB_CALL *drop)(vb_i4 proc, vb_i4 pos, vb_ptr base);
    void (VB_CALL *fault)(vb_i4 proc, vb_i4 pos);
    vb_i4 (VB_CALL *handle)(vb_i4 proc, vb_i4 pos, vb_ptr base, vb_i4 error, vb_i4 line);
    vb_i4 (VB_CALL *next)(vb_i4 proc, vb_i4 pos);
    void (VB_CALL *clear)(void);
    vb_i4 (VB_CALL *finish)(void);
    void (VB_CALL *add_reference)(vb_ptr object);
    void (VB_CALL *release_reference)(vb_ptr object);
    /* SysAllocStringByteLen, SysFreeString and SysReAllocStringLen of Windows */
    vb_ptr (VB_CALL *new_text)(vb_ptr from, vb_u4 bytes);
    void (VB_CALL *free_text)(vb_ptr text);
    vb_i4 (VB_CALL *grow_text)(vb_ptr variable, vb_ptr from, vb_u4 length);
    /* the methods of all objects of the program */
    vb_ptr *methods;
    vb_i4 *pending;
    vb_i4 *floor;
    vb_ptr stack_end;
    vb_ptr limit;
    vb_ptr *state;
    vb_ptr *globals;
    vb_ptr *entries;
    vb_ptr object;
    /* the methods of a Collection */
    vb_ptr collection;
    /* for a procedure that raises an event or is a Declare */
    vb_i4 (VB_CALL *execute_whole)(vb_i4 proc, vb_i4 pos, vb_ptr top, vb_ptr base);
    vb_ptr (VB_CALL *function)(vb_i4 proc, vb_i4 pos);
    vb_i4 (VB_CALL *take_error)(void);
    vb_i4 (VB_CALL *last_error)(void);
    vb_i4 *dll_error;
    vb_i4 *callback_error;
    vb_i4 *refused;
} vb_vm;

static vb_vm vm;
/* the first free slot, and the end of the values that the caller still has when a call fails */
static vb_ptr vb_state[2];

/* an object with the interface cCompiled of the VM. It is never freed */
static vb_i4 VB_CALL vb_object_count(vb_ptr self) { return 1; }
static vb_i4 VB_CALL vb_object_call(vb_ptr self, vb_ptr function, vb_ptr b, vb_i4 *r)
{
    *r = ((vb_i4 (VB_CALL *)(vb_ptr))function)(b);
    return 0;
}
static void *vb_object_methods[8] = {0, (void *)vb_object_count, (void *)vb_object_count, 0, 0, 0, 0, (void *)vb_object_call};
static void *vb_object = (void *)vb_object_methods;

#define vb_top vb_state[0]
#define vb_drop vb_state[1]
/* operands of vm.calculate and vm.convert */
static VB_ALIGN vb_i4 vb_x[VB_SLOT / 2];
#define vb_y (vb_x + VB_SLOT / 4)

#define FAIL(n, code) { p = n; e = code; goto fail; }
#define CHECK(n, call) { if ((e = (call)) != 0) { p = n; goto fail; } }
/* after a call of a DLL */
#define CHECK_CALL(n) { *vm.dll_error = vm.last_error(); if ((*vm.callback_error | *vm.refused) != 0) CHECK(n, vm.take_error()) }
#define VB_FINITE(x) ((x) - (x) == 0)
#define VB_PENDING() (*vm.pending > *vm.floor)

#if defined(_MSC_VER) && !defined(__clang__)
__int64 __emul(int, int);
#pragma intrinsic(__emul)
#define VB_MUL(x, y) __emul(x, y)
#else
#define VB_MUL(x, y) ((vb_i8)(x) * (y))
#endif

/* veb build --unchecked: a Long wraps around, and indexes of arrays are not checked */
#ifdef VB_UNCHECKED
#define VB_OUTSIDE(x) 0
#define ADD_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) + (vb_u4)(y));
#define SUB_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) - (vb_u4)(y));
#define MUL_I4(r, x, y, n) r = (vb_i4)((vb_u4)(x) * (vb_u4)(y));
#else
#define VB_OUTSIDE(x) (x)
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
#define IDIV_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) if (w == -1 && v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = v / w; }
#define MOD_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? 0 : v % w; }
#define NEG_I4(r, x, n) { vb_i4 v = x; if (v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = -v; }

/* a LongPtr of x64. A product of two numbers with 32 bits always fits */
#define MUL_PTR(r, x, y, n) { vb_i8 z; if (vb_multiply(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_ptr)z; }
#define IDIV_PTR(r, x, y, n) { vb_ptr v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) if (w == -1) SUB_I8(r, 0, v, n) else r = v / w; }
#define MOD_PTR(r, x, y, n) { vb_ptr v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? 0 : v % w; }
#define NARROW_I4(r, x, n) { vb_i8 q = x; if (q != (vb_i4)q) FAIL(n, VB_ERR_OVERFLOW) r = (vb_i4)q; }
VB_INLINE vb_i4 vb_multiply(vb_i8 x, vb_i8 y, vb_i8 *z)
{
    *z = (vb_i8)((vb_u8)x * (vb_u8)y);
    if (x == (vb_i4)x && y == (vb_i4)y || x == 0) return 0;
    return x == -1 ? *z == y && y != 0 : *z / x != y;
}

/* the results of smaller types fit in a Long */
#define NARROW_I2(r, x, n) { vb_i4 z = x; if (z != (vb_i2)z) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define NARROW_U1(r, x, n) { vb_i4 z = x; if (z != (vb_u1)z) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define DIV_SMALL(r, x, y, n) { vb_i4 w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = (x) / w; }
#define MOD_SMALL(r, x, y, n) { vb_i4 w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = (x) % w; }

/* a result that is not finite is an error, which the VM finds */
#define CALC_R8(r, x, op, y, code, n) { vb_r8 v = x, w = y, z = v op w; if (!VB_FINITE(z)) CHECK(n, vb_calculate_r8(code, v, w, &z)) r = z; }
#define CALC_R4(r, x, op, y, code, n) { vb_r8 z = (vb_r8)(x) op (vb_r8)(y); if (!(z < 3.4028235677973299E+38 && z > -3.4028235677973299E+38)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_r4)z; }
#define POW_R8(r, x, y, code, n) { vb_r8 z; CHECK(n, vb_calculate_r8(code, x, y, &z)) r = z; }
#define DIV_R4(r, x, y, n) { vb_r4 v = x, w = y; if (w == 0) FAIL(n, v == 0 ? VB_ERR_OVERFLOW : VB_ERR_ZERO) CALC_R4(r, v, /, w, 0, n) }
#define ADD_I8(r, x, y, n) { vb_i8 v = x, w = y, z = (vb_i8)((vb_u8)v + (vb_u8)w); if (((v ^ z) & (w ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I8(r, x, y, n) { vb_i8 v = x, w = y, z = (vb_i8)((vb_u8)v - (vb_u8)w); if (((v ^ w) & (v ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I8(r, x, y, code, n) { I8(vb_x) = x; I8(vb_y) = y; CHECK(n, vm.calculate(code & 0xFF0, code & 15, VB_TOP(vb_x), VB_TOP(vb_y))) r = I8(vb_x); }

/* from Single and Double, halves go to the even number */
#define ROUND_I4(r, x, from, to, n) { vb_r8 v = x; if (!(v >= from && v < to)) FAIL(n, VB_ERR_OVERFLOW) r = vb_round(v); }
#define NARROW_R4(r, x, n) { vb_r8 v = x; if (!(v < 3.4028235677973299E+38 && v > -3.4028235677973299E+38)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_r4)v; }
/* other conversions between numbers */
#define CONVERT(r, x, from, to, n, put, get) { put(vb_x) = x; CHECK(n, vm.convert(from, to, VB_TOP(vb_x))) r = get(vb_x); }

VB_INLINE vb_i4 vb_calculate_r8(vb_i4 code, vb_r8 left, vb_r8 right, vb_r8 *result)
{
    vb_i4 e;
    R8(vb_x) = left;
    R8(vb_y) = right;
    e = vm.calculate(code & 0xFF0, code & 15, VB_TOP(vb_x), VB_TOP(vb_y));
    *result = R8(vb_x);
    return e;
}

/* the lowest bits of the sum are the whole number */
VB_INLINE vb_i4 vb_round(vb_r8 x)
{
    volatile vb_r8 z = x + 6755399441055744.0;
    return *(vb_i4 *)&z;
}

/* values in slots. A number in a Variant has nothing to release */
#define VT(a) (*(vb_u2 *)(a))
#define VB_PLAIN(t) ((t) < 32 && (0x120CFF >> (t) & 1))
#ifdef _WIN64
#define CLEAR(a) { I8(a) = 0; I8((a) + 8) = 0; I8((a) + 16) = 0; }
#define MOVE(a, from) { I8(a) = I8(from); I8((a) + 8) = I8((from) + 8); I8((a) + 16) = I8((from) + 16); }
#else
#define CLEAR(a) { I4(a) = 0; I4((a) + 4) = 0; I4((a) + 8) = 0; }
#define MOVE(a, from) { I8(a) = I8(from); I8((a) + 8) = I8((from) + 8); }
#endif
#define RELEASE(type, a) { if (P(a) != 0) vm.release(type, VB_TOP(a)); }
/* an odd address is a lock and not an array, see LockArray in mdArrays */
#define RELEASE_ARRAY(type, a) { vb_ptr q = P(a); if (q & 1 && !(A_FLAGS(q - 1) & 0x1000)) A_LOCKS(q - 1)--; else if (q != 0) vm.release(type, VB_TOP(a)); }
#define LOCK_ARRAY(a, variable) { vb_ptr q = P(variable); if (q != 0) { if (A_FLAGS(q) & 0x10) q = 0; else { A_LOCKS(q)++; q++; } } P(a) = q; }
#define RELEASE_TEXT(a) { vb_ptr v = P(a); if (v != 0) vm.free_text(v); }
#define RELEASE_VAR(a) { if (!VB_PLAIN(VT(a))) vm.release(11, VB_TOP(a)); }
#define ADD_REFERENCE(o) { if ((o) != 0) { if (P(o) == *vm.methods) I4((o) + VB_WORD)++; else vm.add_reference(o); } }
#define RELEASE_REFERENCE(o) { if ((o) != 0) { if (P(o) == *vm.methods && I4((o) + VB_WORD) > 1) I4((o) + VB_WORD)--; else vm.release_reference(o); } }
#define RELEASE_OBJECT(a) { vb_ptr o = P(a); RELEASE_REFERENCE(o) }
#define LOAD_OBJECT(a, from) { vb_ptr o = P(from); P(a) = o; ADD_REFERENCE(o) }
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
    return x == 0 ? 0 : vm.new_text(x, I4(x - 4));
}

/* the slot at a gets the text x and y */
VB_INLINE vb_i4 vb_concat(vb_ptr a, vb_ptr x, vb_ptr y)
{
    vb_i4 n = VB_SIZE(x), m = VB_SIZE(y);
    vb_ptr r = vm.new_text(0, n + m);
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
        if (e == 0 && x != 0) vm.free_text(x);
        return e;
    }
    if (m == 0) return 0;
    if (!vm.grow_text(a, 0, (vb_u4)(n + m) >> 1)) return VB_ERR_SPACE;
    COPY_BYTES(P(a) + n, y, m);
    return 0;
}

VB_INLINE void vb_store_text(vb_ptr a, vb_ptr y)
{
    vb_ptr x = P(a);
    if (x != y) {
        P(a) = vb_copy(y);
        if (x != 0) vm.free_text(x);
    }
}

/* a gets the text of a slot */
#define MOVE_TEXT(a, from) { vb_ptr w = a, v = P(w); P(w) = P(from); if (v != 0) vm.free_text(v); }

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
    if (n > 13) return P(a) = vm.new_text(x, n * 2);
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
    I4(a) = 8;
    I4(a + 4) = 0;
    P(a + 8) = vb_copy(P(from + 8));
    return 1;
}

VB_INLINE vb_i4 vb_store_var(vb_ptr a, vb_ptr from)
{
    if (VT(a) & 0x4000) return 0;
    RELEASE_VAR(a)
    MOVE(a, from)
    return 1;
}

/* a Variant that refers to a variable */
#define REFER_VAR(a, kind, from) { vb_ptr v = from; I4(a) = kind; I4((a) + 4) = 0; P((a) + 8) = v; P((a) + 8 + VB_WORD) = 0; }
#define VB_VALUE(t) (((t) & 0x4000) == 0 && (t) != 9 && (t) != 13)
VB_INLINE vb_ptr vb_target(vb_ptr a)
{
    return VT(a) == 0x400C ? P(a + 8) : a;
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
#define VAR_I2(a, x) { I4(a) = 2; I4((a) + 8) = x; }
#define VAR_I4(a, x) { I4(a) = 3; I4((a) + 8) = x; }
#define VAR_R8(a, x) { R8((a) + 8) = x; I4(a) = 5; }
#define VAR_BOOL(a, x) { I4(a) = 11; I4((a) + 8) = x; }

VB_INLINE vb_i4 vb_calculate_var(vb_i4 op, vb_ptr a, vb_ptr b)
{
    vb_u4 t = VT(a), u = VT(b);
    vb_r8 z, x, y;
    if (!(VB_IS_WHOLE(t) || t == 5) || !(VB_IS_WHOLE(u) || u == 5)) return 0;
    if (op != '/' && t != 5 && u != 5) {
        vb_i4 v = VB_WHOLE(a), w = VB_WHOLE(b);
        vb_i8 s = op == '+' ? (vb_i8)v + w : op == '-' ? (vb_i8)v - w : VB_MUL(v, w);
        if (s == (vb_i4)s) {
            v = (vb_i4)s;
            if (t == 2 && u == 2 && v == (vb_i2)v) VAR_I2(a, v) else VAR_I4(a, v)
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
    VAR_R8(a, z)
    return 1;
}

/* whole numbers and And, Or, Xor, \ and Mod */
VB_INLINE vb_i4 vb_combine_var(vb_i4 op, vb_ptr a, vb_ptr b)
{
    vb_u4 t = VT(a), u = VT(b);
    vb_i4 x, y;
    if (t == 11 && u == 11 && op != '\\' && op != '%') {
        x = I2(a + 8);
        y = I2(b + 8);
        VAR_BOOL(a, op == '&' ? x & y : op == '|' ? x | y : x ^ y)
        return 1;
    }
    if (!VB_IS_WHOLE(t) || !VB_IS_WHOLE(u)) return 0;
    x = VB_WHOLE(a);
    y = VB_WHOLE(b);
    if (op == '\\' || op == '%') {
        if (y == 0 || y == -1) return 0;
        x = op == '%' ? x % y : x / y;
    } else {
        x = op == '&' ? x & y : op == '|' ? x | y : x ^ y;
    }
    if (t == 2 && u == 2) VAR_I2(a, x) else VAR_I4(a, x)
    return 1;
}

/* the result is in r: less than 0, 0 or more */
VB_INLINE vb_i4 vb_compare_var(vb_ptr a, vb_ptr b, vb_i4 *r)
{
    vb_u4 t = VT(a), u = VT(b);
    if (t == 8 && u == 8) {
        *r = vb_compare(P(a + 8), P(b + 8));
        RELEASE_TEXT(a + 8)
        RELEASE_TEXT(b + 8)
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
    return 0;
}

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
    if (o == 0 || P(o) != vm.collection) return 0;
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
