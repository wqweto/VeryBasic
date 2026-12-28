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
#if defined(_MSC_VER) || defined(__POCC__)
typedef __int64 vb_i8;
typedef unsigned __int64 vb_u8;
#define VB_CALL __stdcall
#define VB_ENTRY __stdcall
#define VB_INLINE static __inline
#define VB_ALIGN __declspec(align(16))
#pragma warning(disable: 4101 4102 4146 4700 4702)
#else
typedef long long vb_i8;
typedef unsigned long long vb_u8;
#define VB_CALL __attribute__((stdcall))
#define VB_ENTRY __attribute__((stdcall))
#define VB_INLINE static inline
#define VB_ALIGN __attribute__((aligned(16)))
#endif
/* an address, as the program sees it in a Long */
typedef vb_i4 vb_ptr;

#define VB_SLOT 16
#define VB_NEXT -1
#define VB_ERR_OVERFLOW 6
#define VB_ERR_SUBSCRIPT 9
#define VB_ERR_ZERO 11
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
/* the VM counts slots by their address divided by 4 */
#define VB_TOP(a) ((vb_i4)((vb_u4)(a) >> 2))

/* functions and data of the VM, the last ones are filled by vb_start. The order is known to mdVm.bas */
typedef struct {
    vb_i4 (VB_CALL *execute)(vb_i4 pos, vb_i4 top, vb_i4 base);
    vb_i4 (VB_CALL *calculate)(vb_i4 family, vb_i4 type, vb_i4 left, vb_i4 right);
    vb_i4 (VB_CALL *convert)(vb_i4 from, vb_i4 to, vb_i4 top);
    void (VB_CALL *release)(vb_i4 type, vb_i4 top);
    vb_ptr (VB_CALL *allocate)(vb_i4 type);
    void (VB_CALL *drop)(vb_i4 proc, vb_i4 pos, vb_i4 base);
    void (VB_CALL *fault)(vb_i4 proc, vb_i4 pos);
    vb_i4 (VB_CALL *handle)(vb_i4 proc, vb_i4 pos, vb_i4 base, vb_i4 error, vb_i4 line);
    vb_i4 (VB_CALL *next)(vb_i4 proc, vb_i4 pos);
    void (VB_CALL *clear)(void);
    vb_i4 (VB_CALL *finish)(void);
    vb_i4 *pending;
    vb_i4 *floor;
    vb_ptr stack_end;
    vb_ptr limit;
    vb_ptr *state;
    vb_ptr *globals;
    vb_ptr *entries;
} vb_vm;

static const vb_vm *vm;
/* the first free slot, and the end of the values that the caller still has when a call fails */
static vb_ptr vb_state[2];
#define vb_top vb_state[0]
#define vb_drop vb_state[1]
/* operands of vm->calculate and vm->convert */
static VB_ALIGN vb_i4 vb_x[8];

#define FAIL(n, code) { p = n; e = code; goto fail; }
#define CHECK(n, call) { if ((e = (call)) != 0) { p = n; goto fail; } }
#define VB_FINITE(x) ((x) - (x) == 0)
#define VB_PENDING() (*vm->pending > *vm->floor)

#if defined(_MSC_VER)
__int64 __emul(int, int);
#pragma intrinsic(__emul)
#define VB_MUL(x, y) __emul(x, y)
#else
#define VB_MUL(x, y) ((vb_i8)(x) * (y))
#endif

#if defined(__GNUC__) && __GNUC__ >= 5 || defined(__clang__)
#define ADD_I4(r, x, y, n) { vb_i4 z; if (__builtin_sadd_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I4(r, x, y, n) { vb_i4 z; if (__builtin_ssub_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I4(r, x, y, n) { vb_i4 z; if (__builtin_smul_overflow(x, y, &z)) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#else
#define ADD_I4(r, x, y, n) { vb_i4 v = x, w = y, z = (vb_i4)((vb_u4)v + (vb_u4)w); if (((v ^ z) & (w ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define SUB_I4(r, x, y, n) { vb_i4 v = x, w = y, z = (vb_i4)((vb_u4)v - (vb_u4)w); if (((v ^ w) & (v ^ z)) < 0) FAIL(n, VB_ERR_OVERFLOW) r = z; }
#define MUL_I4(r, x, y, n) { vb_i8 z = VB_MUL(x, y); if (z != (vb_i4)z) FAIL(n, VB_ERR_OVERFLOW) r = (vb_i4)z; }
#endif
#define IDIV_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) if (w == -1 && v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = v / w; }
#define MOD_I4(r, x, y, n) { vb_i4 v = x, w = y; if (w == 0) FAIL(n, VB_ERR_ZERO) r = w == -1 ? 0 : v % w; }
#define NEG_I4(r, x, n) { vb_i4 v = x; if (v == (-2147483647 - 1)) FAIL(n, VB_ERR_OVERFLOW) r = -v; }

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
#define MUL_I8(r, x, y, code, n) { I8(vb_x) = x; I8(vb_x + 4) = y; CHECK(n, vm->calculate(code & 0xFF0, code & 15, VB_TOP(vb_x), VB_TOP(vb_x + 4))) r = I8(vb_x); }

/* from Single and Double, halves go to the even number */
#define ROUND_I4(r, x, from, to, n) { vb_r8 v = x; if (!(v >= from && v < to)) FAIL(n, VB_ERR_OVERFLOW) r = vb_round(v); }
#define NARROW_R4(r, x, n) { vb_r8 v = x; if (!(v < 3.4028235677973299E+38 && v > -3.4028235677973299E+38)) FAIL(n, VB_ERR_OVERFLOW) r = (vb_r4)v; }
/* other conversions between numbers */
#define CONVERT(r, x, from, to, n, put, get) { put(vb_x) = x; CHECK(n, vm->convert(from, to, VB_TOP(vb_x))) r = get(vb_x); }

VB_INLINE vb_i4 vb_calculate_r8(vb_i4 code, vb_r8 left, vb_r8 right, vb_r8 *result)
{
    vb_i4 e;
    R8(vb_x) = left;
    R8(vb_x + 4) = right;
    e = vm->calculate(code & 0xFF0, code & 15, VB_TOP(vb_x), VB_TOP(vb_x + 4));
    *result = R8(vb_x);
    return e;
}

/* the lowest bits of the sum are the whole number */
VB_INLINE vb_i4 vb_round(vb_r8 x)
{
    volatile vb_r8 z = x + 6755399441055744.0;
    return *(vb_i4 *)&z;
}

/* a Variant has nothing to release when its type is a number */
#define RELEASE(type, a) { if (I4(a) != 0) vm->release(type, VB_TOP(a)); }
#define RELEASE_VAR(type, a) { if ((vb_u2)I2(a) >= 8) vm->release(type, VB_TOP(a)); }
#define CLEAR(a) { I4(a) = 0; I4((a) + 4) = 0; I4((a) + 8) = 0; }
#define MOVE(a, from) { I8(a) = I8(from); I8((a) + 8) = I8((from) + 8); }
