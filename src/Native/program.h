/* What a program without a VM needs for its classes: objects that are COM objects for everyone else, calls by name and
   events. runtime.h comes before it, the tables with the names after it */

#define VB_ERR_INTERFACE 430
#define VB_ERR_NO_NAMED 446
#define VB_ERR_NAME 448
#define VB_ERR_OPTIONAL 449
#define VB_ERR_ARGUMENTS 450
#define VB_ERR_NO_RESULT 451
#define VB_ERR_EVENTS 459
#define VB_ERR_FIELD 461

/* kinds of members, those of IDispatch */
#define M_METHOD 1
#define M_GET 2
#define M_LET 4
#define M_SET 8

/* what the program knows about its procedures and classes. A text is the address of its first character */
#define F_BYREF 1
#define F_OPTIONAL 2
#define F_REST 4
#define F_PUBLIC 1
#define F_DEFAULT 2
#define F_ENUMERATOR 4

/* a default value: the type of a Variant, a text, and the bits of a number */
typedef struct {
    vb_i4 type;
    vb_ptr text;
    vb_i4 bits[2];
} vb_value;

typedef struct {
    vb_ptr name;
    vb_i4 type;
    vb_i4 flags;
    const vb_value *value;
} vb_param;

/* the entry takes its arguments from slots, which stay with the caller, and gives the result to a slot. The code is the
   procedure itself */
typedef struct {
    void (VB_ENTRY *entry)(vb_ptr b, vb_ptr r);
    vb_ptr code;
    vb_i4 count;
    vb_i4 result;
    const vb_param *params;
} vb_procedure;

typedef struct {
    vb_ptr name;
    vb_i4 type;
    vb_i4 offset;
    vb_i4 flags;
} vb_field;

/* target is the procedure of the class that this one implements, or the event */
typedef struct {
    vb_ptr name;
    vb_i4 kind;
    vb_i4 flags;
    vb_i4 id;
    vb_i4 number;
    vb_i4 target;
    const vb_procedure *procedure;
    vb_ptr params;
} vb_member;

/* what other programs see of a class in a DLL. The methods come after those of IDispatch */
typedef struct {
    vb_ptr name;
    vb_ptr class_text;
    vb_ptr interface_text;
    vb_i4 type;
    vb_i4 creatable;
    vb_i4 class_id[4];
    vb_i4 interface_id[4];
    void *const *methods;
} vb_shared;

typedef struct {
    vb_ptr name;
    vb_i4 kind;
    vb_i4 size;
    vb_i4 field_count;
    const vb_field *fields;
    vb_i4 method_count;
    const vb_member *methods;
    vb_i4 interface_count;
    const vb_i4 *interfaces;
    vb_i4 base_field;
    vb_i4 object_field;
    vb_i4 base;
    vb_i4 element;
    const vb_procedure *start;
    const vb_procedure *end;
    const vb_i4 *class_id;
    const vb_i4 *interface_id;
    const vb_shared *shared;
    vb_i4 is_direct;
    vb_ptr prog_id;
    vb_i4 project;
    void **table;
    vb_i4 table_base;
} vb_class;
#define C_CLASS 2
#define C_EXTERNAL 5
#define C_SINK 6
VB_SHARE const vb_class *const *vb_classes;
#define CLASS(t) (vb_classes[(t) - VB_FIRST_TYPE])

/* a call by name. The names are those of the last arguments */
typedef struct {
    vb_i4 kind;
    vb_i4 count;
    vb_ptr name;
    vb_ptr interface_name;
    vb_i4 named_count;
    const vb_ptr *named;
    vb_i4 *place;
    vb_i4 is_default;
} vb_call_name;

/* for a call from outside: the number of a wrong argument, or that the member itself has failed */
#define PLACE_UNKNOWN (-1)
#define PLACE_NONE (-2)

#ifdef VB_THREADS
/* an EXE where each thread has its own objects and module variables, as in a DLL. A thread gets them when it calls the
   program for the first time, and the Main of a project runs with the first object of one of its classes */
VB_CODE void own_open_thread(vb_i4 other);
VB_CODE void own_start_project(vb_i4 project);
#endif

/* an object starts with the address of its methods */
#define O_HEADER (16 + 2 * VB_WORD)
#define O_REFERENCES(o) I4((o) + VB_WORD)
#define O_TYPE(o) I4((o) + VB_WORD + 4)
#define O_ENDED(o) I4((o) + VB_WORD + 8)
#define O_VIEWS(o) P((o) + (VB_WORD == 8 ? 24 : 16))
#define O_THREAD(o) I4((o) + 20)
#define O_ENDING 1
#define O_BOUND 2
#define FIELD(o, c, i) ((o) + O_HEADER + (c)->fields[(i) - 1].offset)

VB_CODE vb_i4 VB_CALL object_query(vb_ptr self, vb_ptr id, vb_ptr *r);
VB_CODE vb_i4 VB_CALL view_query(vb_ptr self, vb_ptr id, vb_ptr *r);

/* ISupportErrorInfo is the same for all objects */
static const vb_i4 id_support[4] = {(vb_i4)0xDF0B3D60, 0x101B548F, 0x0008658E, 0x19D12B2B};
static vb_ptr own_get_support(void);
static const vb_i4 id_container[4] = {0x11B, 0, 0xC0, 0x46000000};

/* an interface from a type library that a class implements has an address of its own, which lives as long as the object */
typedef struct vb_view {
    vb_ptr methods;
    vb_ptr object;
    struct vb_view *next;
    vb_i4 type;
} vb_view;
#define own_is_view(o) (*(vb_ptr *)P(o) == (vb_ptr)view_query)

/* the methods of an interface in a class, made by the compiler */
typedef struct {
    vb_i4 class_type;
    vb_i4 type;
    void *const *methods;
} vb_table;
VB_SHARE const vb_table *vb_tables;
static vb_i4 own_is_own(vb_ptr o)
{
    return o != 0 && *(vb_ptr *)P(o) == (vb_ptr)object_query;
}

static vb_ptr own_get_collection_name(void)
{
    static const struct { vb_i4 n; vb_u2 s[11]; } collection = {20, {'C', 'o', 'l', 'l', 'e', 'c', 't', 'i', 'o', 'n', 0}};
    return (vb_ptr)collection.s;
}

static vb_ptr own_get_class_name(vb_ptr o)
{
    if (own_is_collection(o)) return own_get_collection_name();
    return own_is_own(o) ? CLASS(O_TYPE(o))->name : 0;
}

/* the object itself */
static vb_ptr own_unview(vb_ptr o)
{
    return o != 0 && own_is_view(o) ? ((vb_view *)o)->object : o;
}

static vb_i4 own_find_field(const vb_class *c, vb_ptr name, vb_i4 length);

/* an interface of the object that is the base of a user control or a form stands for all of it, as in COM */
static vb_ptr own_outer(vb_ptr o)
{
    static const unsigned short name[] = {'_', 'W', 'h', 'o', 'l', 'e'};
    vb_i4 f = own_is_own(o) ? own_find_field(CLASS(O_TYPE(o)), (vb_ptr)name, 6) : 0;
    vb_ptr r = f == 0 ? 0 : P(FIELD(o, CLASS(O_TYPE(o)), f));
    return r == 0 ? o : r;
}

static vb_ptr own_whole(vb_ptr o)
{
    return o != 0 && own_is_view(o) ? own_outer(((vb_view *)o)->object) : o;
}

/* errors of COM have the numbers of VB6 */
static vb_i4 own_automation_error(vb_i4 h)
{
    if (h == 0) return 0;
    switch ((vb_u4)h) {
    case 0x80004001u: return 445;
    case 0x80020010u: return 49;
    case 0x80004002u: return VB_ERR_INTERFACE;
    case 0x80004004u: return 287;
    case 0x80020012u: return VB_ERR_ZERO;
    case 0x80030002u: return 432;
    case 0x80030003u: return 76;
    case 0x80030005u: case 0x80070005u: return 70;
    case 0x80030020u: return 75;
    case 0x80030050u: return 58;
    case 0x80030070u: return 61;
    case 0x800401F3u: case 0x80080005u: return VB_ERR_CREATE;
    case 0x8007000Eu: return VB_ERR_MEMORY;
    case 0x80070057u: return VB_ERR_CALL;
    case 0x800706BAu: return 462;
    case 0x80020003u: case 0x80020006u: return VB_ERR_MEMBER;
    case 0x80020004u: return VB_ERR_NAME;
    case 0x80020005u: case 0x80028CA0u: return VB_ERR_TYPE;
    case 0x80020007u: return VB_ERR_NO_NAMED;
    case 0x8002000Au: return VB_ERR_OVERFLOW;
    case 0x8002000Bu: return VB_ERR_SUBSCRIPT;
    case 0x8002000Eu: return VB_ERR_ARGUMENTS;
    case 0x8002000Fu: return VB_ERR_OPTIONAL;
    }
    return ((vb_u4)h & 0xFFFF0000u) == 0x800A0000u ? h & 0xFFFF : h;
}

/* names. Most are the same letter by letter, others are compared as StrComp does it */
static vb_i4 own_same_characters(vb_ptr x, vb_i4 n, vb_ptr y, vb_i4 m)
{
    vb_i4 i;
    if (n != m) return 0;
    for (i = 0; i < n; i++) {
        vb_u4 c = VT(x + i * 2), d = VT(y + i * 2);
        if (c == d) continue;
        if (c > 127 || d > 127) return f_CompareStringW(VB_LOCALE, 1, x, n, y, m) == 2;
        if ((c | 32) != (d | 32) || (c | 32) < 97 || (c | 32) > 122) return 0;
    }
    return 1;
}

static vb_i4 own_same_text(vb_ptr x, vb_ptr y)
{
    return own_same_characters(x, VB_SIZE(x) >> 1, y, VB_SIZE(y) >> 1);
}

static vb_i4 own_length(vb_ptr s)
{
    vb_i4 n = 0;
    while (VT(s + n * 2) != 0) n++;
    return n;
}

/* members of a class, 0 if there is none. Without a name it is the default member */
static vb_i4 own_find_method(const vb_class *c, vb_ptr name, vb_i4 length, vb_i4 kinds)
{
    vb_i4 i;
    for (i = 1; i <= c->method_count; i++) {
        const vb_member *m = &c->methods[i - 1];
        if ((m->kind & kinds) == 0 || !(m->flags & F_PUBLIC)) continue;
        if (length == 0 ? m->flags & F_DEFAULT : own_same_characters(m->name, VB_SIZE(m->name) >> 1, name, length)) return i;
    }
    return 0;
}

static vb_i4 own_find_field(const vb_class *c, vb_ptr name, vb_i4 length)
{
    vb_i4 i;
    if (length == 0) return 0;
    for (i = 1; i <= c->field_count; i++) {
        if (c->fields[i - 1].flags & F_PUBLIC && own_same_characters(c->fields[i - 1].name, VB_SIZE(c->fields[i - 1].name) >> 1, name, length)) return i;
    }
    return 0;
}

/* the name of a type without the name of its library */
static vb_ptr own_short_name(vb_ptr name, vb_i4 *length)
{
    vb_i4 i, n = VB_SIZE(name) >> 1, first = 0;
    for (i = 0; i < n; i++) {
        if (VT(name + i * 2) == '.') first = i + 1;
    }
    *length = n - first;
    return name + first * 2;
}

/* a method that stands for the one of an implemented class: Class_Name. Without the name of a class all are searched */
static vb_i4 own_find_implementation(const vb_class *c, vb_ptr class_name, vb_ptr name, vb_i4 kinds)
{
    vb_i4 i, j, n, k = VB_SIZE(name) >> 1;
    for (i = 0; i < c->interface_count; i++) {
        vb_ptr full = CLASS(c->interfaces[i])->name, part = own_short_name(full, &n);
        if (n > 0 && VT(part) == '_') {
            /* VB cannot write the underscore of a hidden interface */
            part += 2;
            n--;
        }
        if (VB_SIZE(class_name) != 0 && !own_same_characters(full, VB_SIZE(full) >> 1, class_name, (VB_SIZE(class_name) >> 1) - 1)) continue;
        for (j = 1; j <= c->method_count; j++) {
            const vb_member *m = &c->methods[j - 1];
            if ((m->kind & kinds) == 0 || VB_SIZE(m->name) >> 1 != n + 1 + k || VT(m->name + n * 2) != '_') continue;
            if (own_same_characters(m->name, n, part, n) && own_same_characters(m->name + n * 2 + 2, k, name, k)) return j;
        }
    }
    return 0;
}

/* the procedure of a class for a method of another one that it implements */
static const vb_procedure *own_find_virtual(const vb_class *c, vb_i4 number)
{
    vb_i4 i;
    for (i = 0; i < c->method_count; i++) {
        if (c->methods[i].target == number || c->methods[i].number == number) return c->methods[i].procedure;
    }
    return 0;
}

/* the object in the field that VB_Base names, and the one from a type library */
static vb_ptr own_base(vb_ptr o)
{
    const vb_class *c;
    if (!own_is_own(o)) return 0;
    c = CLASS(O_TYPE(o));
    return c->base_field == 0 ? 0 : P(FIELD(o, c, c->base_field));
}

static vb_ptr own_library_object(vb_ptr o)
{
    const vb_class *c;
    if (!own_is_own(o)) return 0;
    c = CLASS(O_TYPE(o));
    return c->object_field == 0 ? 0 : P(FIELD(o, c, c->object_field));
}

/* another interface of an object, with a reference */
static vb_ptr own_query(vb_ptr o, const vb_i4 *id)
{
    vb_ptr r = 0;
    if (o == 0 || id == 0 || VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, (vb_ptr)id, (vb_ptr)&r) != 0) return 0;
    return r;
}

/* IDispatch with the members of the object. One that is a part of an object of the program gives that of the whole object,
   which asks the part again */
static vb_ptr own_query_members(vb_ptr o)
{
    vb_ptr r = own_query(o, id_dispatch);
    if (r == 0 || r == o || own_library_object(own_unview(r)) != o) return r;
    own_release_reference(r);
    own_add_reference(o);
    return o;
}

/* the program ends with a message about the error, and the text of the current error */
VB_CODE void own_end_program(vb_i4 e);
VB_CODE void own_error_text(vb_ptr variable);

/* the text stays that of the old number */
static void own_keep_text(void)
{
    vb_ptr text = 0;
    if (vb_err.number == 0 || vb_err.description != 0) return;
    own_error_text((vb_ptr)&text);
    vb_err.description = text;
}

static vb_i4 x_leterr_number(vb_ptr a)
{
    own_keep_text();
    vb_err.number = I4(a);
    return 0;
}

/* as in VB6 what is left out stays from the last error, unless Err was cleared */
static vb_i4 x_err_raise(vb_ptr a)
{
    vb_i4 i, e, n = I4(a);
    vb_ptr s;
    if (n == 0 || n > VB_MAX_ERROR) return VB_ERR_CALL;
    if (n < 0) n = (vb_u4)n == 0x80040154u ? VB_ERR_CREATE : own_automation_error(n);
    own_keep_text();
    for (i = 1; i < 5; i++) {
        s = a + i * VB_SLOT;
        if (VT(s) == 10) continue;
        if ((e = own_conv_var(s, i == 4 ? T_LONG : T_STR)) != 0) return e;
        if (i == 4) {
            vb_err.help_context = I4(s);
        } else {
            vb_ptr *t = i == 1 ? &vb_err.source : i == 2 ? &vb_err.description : &vb_err.help_file;
            if (*t != 0) f_SysFreeString(*t);
            *t = P(s);
        }
        P(s) = 0;
    }
    vb_err.number = n;
    vb_err.raised = 1;
    return n;
}


#define MAX_ARGUMENTS 60
/* an array of slots */
#define SLOTS(name, n) vb_ptr name[(n) * VB_SLOT / VB_WORD]

/* calls a procedure that has no way to give an error to its caller */
static vb_i4 own_run(const vb_procedure *q, vb_ptr b, vb_ptr r)
{
    vb_handler c;
    VB_CATCH(c)
    if (own_enter(c.registers)) {
        VB_LEAVE(c)
        return c.error;
    }
    q->entry(b, r);
    VB_LEAVE(c)
    return 0;
}

static vb_i4 own_has_memory(vb_i4 t)
{
    return KIND(t) == K_FIXED;
}

VB_SHARE void *vb_object_table[7];

/* releases a field. A UDT and a fixed-length text are in the object itself */
static void own_release_field(vb_i4 t, vb_ptr a)
{
    if (KIND(t) == K_RECORD || KIND(t) == K_TEXT) own_clear(t, a);
    else if (own_is_owned(t) || own_slot(t) == T_ARR) own_release(t, a);
}

/* an error with a text of its own */
static vb_i4 own_fail_text(vb_i4 e, const char *text)
{
    vb_i4 i, n = 0;
    while (text[n] != 0) n++;
    own_clear_error();
    vb_err.number = e;
    vb_err.description = f_SysAllocStringByteLen(0, n * 2);
    for (i = 0; i < n; i++) VT(vb_err.description + i * 2) = (vb_u2)text[i];
    vb_err.raised = 1;
    return e;
}

/* AddressOf with a method. Each procedure has a number of functions, which know their object by its place. The object is
   not kept, so its places are free after its end */
typedef struct vb_pool {
    vb_ptr *objects;
    void *const *functions;
    vb_i4 count;
    vb_i4 number;
    struct vb_pool *next;
} vb_pool;
VB_SHARE vb_pool *vb_pools;
/* with several apartments the objects are after the module variables */
#ifdef VB_APARTMENT
#define POOL(x) ((vb_ptr *)(own_get_local() + VB_LOCAL_HEAD + (vb_ptr)(x)->objects))
#else
#define POOL(x) (x)->objects
#endif

static void own_unbind(vb_ptr o)
{
    vb_pool *x;
    vb_i4 i;
    for (x = vb_pools; x != 0; x = x->next) {
        for (i = 0; i < x->count; i++) {
            if (POOL(x)[i] == o) POOL(x)[i] = 0;
        }
    }
}

static vb_i4 x_method_address(vb_ptr a, vb_i4 number)
{
    vb_ptr o = P(a);
    const vb_class *c;
    vb_pool *x;
    vb_i4 i, place = -1;
    if (o == 0) return VB_ERR_NOTHING;
    if (!own_is_own(o)) return VB_ERR_MEMBER;
    c = CLASS(O_TYPE(o));
    for (i = 0; i < c->method_count; i++) {
        if (c->methods[i].target == number) number = c->methods[i].number;
    }
    for (x = vb_pools; x != 0 && x->number != number; x = x->next) { }
    if (x == 0) return VB_ERR_MEMBER;
    for (i = 0; i < x->count; i++) {
        if (POOL(x)[i] == o) {
            place = i;
            break;
        }
        if (POOL(x)[i] == 0 && place < 0) place = i;
    }
    if (place < 0) return own_fail_text(VB_ERR_MEMORY, "Too many addresses of methods, Attribute App.MaxMethodAddresses sets their number");
    POOL(x)[place] = o;
    O_ENDED(o) |= O_BOUND;
    own_release_reference(o);
    P(a) = (vb_ptr)x->functions[place];
    return 0;
}

/* the last reference is gone. Class_Terminate runs once and can keep the object */
static void own_destroy(vb_ptr o)
{
    const vb_class *c = CLASS(O_TYPE(o));
    vb_i4 i;
    if (!(O_ENDED(o) & O_ENDING)) {
        O_ENDED(o) |= O_ENDING;
        if (c->end != 0) {
            O_REFERENCES(o) = 1;
            i = own_run(c->end, (vb_ptr)&o, 0);
            /* as in VB6 nobody can handle it */
            if (i != 0) own_end_program(i);
            if (--O_REFERENCES(o) != 0) return;
        }
    }
    O_REFERENCES(o) = 1;
    if (O_ENDED(o) & O_BOUND) own_unbind(o);
    while (O_VIEWS(o) != 0) {
        vb_ptr v = O_VIEWS(o);
        O_VIEWS(o) = (vb_ptr)((vb_view *)v)->next;
        FREE(v);
    }
    for (i = 1; i <= c->field_count; i++) own_release_field(c->fields[i - 1].type, FIELD(o, c, i));
    FREE(o);
}

static void own_add_reference(vb_ptr o)
{
    if (o == 0) return;
    if (own_is_own(o)) O_REFERENCES(o)++;
    else (*(vb_i4 (VB_CALL ***)(vb_ptr))o)[1](o);
}

/* a module variable can have an object whose Release the program has written without its parameter. DispCallFunc takes that
   too, a direct call leaves the stack wrong for an optimized caller */
VB_SHARE vb_i4 vb_is_ending;

static void own_release_last(vb_ptr o)
{
    vb_i8 result[2];
    f_DispCallFunc(o, 2 * sizeof(vb_ptr), 4, 3, 0, 0, 0, (vb_ptr)result);
}

static void own_release_reference(vb_ptr o)
{
    if (o == 0) return;
    if (vb_is_ending && !own_is_own(o)) {
        own_release_last(o);
        return;
    }
    if (!own_is_own(o)) (*(vb_i4 (VB_CALL ***)(vb_ptr))o)[2](o);
    else if (--O_REFERENCES(o) == 0) own_destroy(o);
}

/* the methods that every object has */
static vb_ptr own_view(vb_ptr o, vb_ptr id);

#ifndef VB_PART
VB_CODE vb_i4 VB_CALL object_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    vb_ptr o;
    *r = 0;
    if (own_same_id(id, id_unknown) || own_same_id(id, id_dispatch)) {
        O_REFERENCES(self)++;
        *r = self;
        return 0;
    }
    if (own_same_id(id, id_support)) {
        *r = own_get_support();
        return 0;
    }
#ifdef VB_LIBRARY
    if (CLASS(O_TYPE(self))->shared != 0 && own_same_id(id, CLASS(O_TYPE(self))->shared->interface_id)) {
        O_REFERENCES(self)++;
        *r = self;
        return 0;
    }
#endif
    if ((*r = own_view(self, id)) == 0) {
        /* an object that is a part of this one asks it, the base has the object that answers */
        o = own_library_object(own_base(self));
        if (o == 0) o = own_library_object(self);
        if (o != 0 && VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, id, (vb_ptr)r) == 0) return 0;
        *r = 0;
    }
    for (o = own_base(self); *r == 0 && o != 0; o = own_base(o)) *r = own_view(o, id);
    for (o = self; *r == 0 && o != 0; o = own_base(o)) {
        if (CLASS(O_TYPE(o))->class_id != 0 && own_same_id(id, CLASS(O_TYPE(o))->class_id)) *r = self;
    }
    if (*r == 0) return (vb_i4)0x80004002;
    own_add_reference(*r);
    return 0;
}
#endif

static vb_i4 VB_CALL object_add_reference(vb_ptr self)
{
    return ++O_REFERENCES(self);
}

static vb_i4 VB_CALL object_release(vb_ptr self)
{
    vb_i4 n = O_REFERENCES(self) - 1;
    own_release_reference(self);
    return n;
}

static vb_i4 VB_CALL object_info_count(vb_ptr self, vb_i4 *r)
{
    *r = 0;
    return 0;
}

static vb_i4 VB_CALL object_info(vb_ptr self, vb_i4 n, vb_i4 locale, vb_ptr *r)
{
    if (r != 0) *r = 0;
    return (vb_i4)0x80004001;
}

static vb_i4 own_find_names(vb_ptr o, const vb_ptr *names, vb_i4 n, vb_i4 *r)
{
    static const vb_i4 none[4];
    return VB_METHOD(o, 5, (vb_ptr, vb_ptr, vb_ptr, vb_i4, vb_i4, vb_ptr))(o, (vb_ptr)none, (vb_ptr)names, n, VB_LOCALE, (vb_ptr)r);
}

static vb_i4 own_is_newenum(vb_ptr name, vb_i4 length)
{
    static const vb_u2 text[8] = {'_', 'N', 'e', 'w', 'E', 'n', 'u', 'm'};
    vb_i4 i;
    if (length != 8) return 0;
    for (i = 0; i < 8; i++) {
        if (VT(name + i * 2) != text[i]) return 0;
    }
    return 1;
}

/* an object from outside knows the name, or it has a default member. The name ends with a zero */
static vb_i4 own_has_member(vb_ptr o, vb_ptr name, vb_i4 length)
{
    vb_i4 id, r = 0;
    vb_ptr d;
    if (length == 0 || own_is_newenum(name, length)) return 1;
    if ((d = own_query_members(o)) != 0) {
        r = own_find_names(d, &name, 1, &id) == 0;
        own_release_reference(d);
    }
    return r;
}

/* of a user control others see what its class has and the members of its extender, a form has none of those that only
   controls have */
static vb_i4 own_is_hidden_member(const vb_class *base, vb_ptr name, vb_i4 length)
{
    static const char extender[] = " name index object parent container left top width height visible tag tooltiptext tabindex tabstop causesvalidation"
    " helpcontextid whatsthishelpid showwhatsthis dragicon dragmode drag move setfocus zorder align cancel default"
    " databindings datachanged datafield dataformat datamember datasource ";
    static const char not_in_forms[] = " index object parent container tooltiptext tabindex tabstop causesvalidation whatsthishelpid showwhatsthis"
    " dragicon dragmode drag align cancel default ";
    const char *list;
    vb_i4 i, found = 0, is_form;
    if (length < 0) length = 0;
    is_form = own_same_name(base->name, "Form");
    if (!is_form && !own_same_name(base->name, "UserControl")) return 0;
    for (list = is_form ? not_in_forms : extender; *list != 0 && !found; list++) {
        if (*list != ' ') continue;
        for (i = 0; i < length && list[i + 1] != 0 && list[i + 1] == (VT(name + i * 2) | 32); i++);
        found = length > 0 && i == length && list[i + 1] == ' ';
    }
    return is_form ? found : !found;
}

/* the object that has the member, this one or one that VB_Base names. The members of one from a type library come after
   those of the object itself and of its base. What VB6 does not show outside of a form or a control is not found */
static vb_ptr own_find_owner(vb_ptr o, vb_ptr name, vb_i4 length, vb_i4 kinds)
{
    vb_ptr other = own_library_object(o), found = own_is_own(o) ? o : 0, base;
    vb_i4 level = 0;
    while (found != 0) {
        const vb_class *c;
        if (++level == 3 && other != 0 && own_has_member(other, name, length)) return other;
        if (!own_is_own(found)) break;
        c = CLASS(O_TYPE(found));
        if (level > 1 && own_is_hidden_member(c, name, length)) break;
        base = own_base(found);
        if (own_find_field(c, name, length) != 0 || own_find_method(c, name, length, kinds) != 0) {
            /* what the extender has is not asked from the control, except for those that only some controls have */
            if (level > 1 || base == 0 || !own_is_own(base) || !own_same_name(CLASS(O_TYPE(base))->name, "UserControl")
                || own_same_name(name, "align") || own_same_name(name, "cancel") || own_same_name(name, "default")
                || own_is_hidden_member(CLASS(O_TYPE(base)), name, length)) return found;
        }
        found = base;
    }
    return level < 3 && other != 0 && own_has_member(other, name, length) ? other : o;
}

/* classes */
static vb_i4 own_find_interface(const vb_class *c, vb_i4 t)
{
    vb_i4 i;
    for (i = 0; i < c->interface_count; i++) {
        if (c->interfaces[i] == t) return 1;
        if (CLASS(t)->interface_id != 0 && CLASS(c->interfaces[i])->interface_id != 0 && own_same_id((vb_ptr)CLASS(t)->interface_id, CLASS(c->interfaces[i])->interface_id)) return 1;
    }
    return 0;
}

#ifdef VB_THREADS
/* what a proxy gives for an object of another thread. The name is only for this process and this program */
#define ID_CLASS 0x50000000
static void own_make_class_name(vb_u2 *s)
{
    vb_u4 x = f_GetCurrentProcessId();
    vb_i4 i;
    s[0] = 'V'; s[1] = 'e'; s[2] = 'b';
    for (i = 0; i < 16; i++) {
        vb_u4 c = x >> (i & 7) * 4 & 15;
        s[3 + i] = (vb_u2)(c < 10 ? '0' + c : 'A' + c - 10);
        if (i == 7) x = (vb_u4)(vb_uptr)vb_object_table;
    }
    s[19] = 0;
}

/* the class of an object of the program that is on another thread, 0 for any other object */
static vb_i4 own_find_names(vb_ptr o, const vb_ptr *names, vb_i4 n, vb_i4 *r);
static vb_i4 own_far_class(vb_ptr o)
{
    vb_u2 s[20];
    vb_ptr name = (vb_ptr)s, d;
    vb_i4 id = 0, h;
    if (o == 0 || own_is_own(o) || own_is_collection(o) || (d = own_query(o, id_dispatch)) == 0) return 0;
    own_make_class_name(s);
    h = own_find_names(d, &name, 1, &id);
    own_release_reference(d);
    return h == 0 && (id & 0x7F000000) == ID_CLASS ? id & 0xFFFFFF : 0;
}
#endif

static vb_i4 own_is_instance(vb_ptr o, vb_i4 t)
{
    const vb_class *c;
    vb_ptr p;
    if (t < VB_FIRST_TYPE) return 1;
    if (CLASS(t)->kind == C_SINK) t = CLASS(t)->element;
    c = CLASS(t);
    o = own_unview(o);
    if (own_is_own(o)) {
        if (O_TYPE(o) == t || own_find_interface(CLASS(O_TYPE(o)), t)) return 1;
        return c->kind == C_EXTERNAL && c->interface_id != 0 && (own_same_id((vb_ptr)c->interface_id, id_unknown) || own_same_id((vb_ptr)c->interface_id, id_dispatch));
    }
    if (own_is_collection(o) && c->kind == C_EXTERNAL && own_same_text(c->name, own_get_class_name(o))) return 1;
#ifdef VB_THREADS
    if (c->kind == C_CLASS) return c->project != 0 && own_far_class(o) == t;
#endif
    if (c->interface_id != 0) {
        p = own_query(o, c->interface_id);
        own_release_reference(p);
        return p != 0;
    }
    if (c->kind == C_EXTERNAL) {
        vb_ptr name = 0;
        vb_i4 r;
        vb_class_name(o, (vb_ptr)&name);
        r = own_same_text(name, c->name);
        if (name != 0) f_SysFreeString(name);
        return r;
    }
    return 0;
}

/* the object of the program that the one from a library is a part of, with a reference of its own, or 0 */
static vb_ptr own_query_whole(vb_ptr o)
{
    vb_ptr p = own_query(o, id_dispatch);
    if (p != 0 && !own_is_own(p)) {
        own_release_reference(p);
        p = 0;
    }
    return p;
}

static vb_i4 own_is_kind(vb_ptr o, vb_i4 t)
{
    vb_ptr other = own_library_object(o = own_whole(o));
    if (t == T_OBJ) return 1;
    if (o != 0 && !own_is_own(o) && !own_is_instance(o, t) && (other = own_query_whole(o)) != 0) {
        vb_i4 r = own_is_kind(other, t);
        own_release_reference(other);
        return r;
    }
    while (o != 0) {
        if (own_is_instance(o, t)) return 1;
        o = own_base(o);
    }
    return other != 0 && own_is_instance(other, t);
}

static vb_i4 own_replace(vb_ptr a, vb_ptr found)
{
    vb_ptr o = P(a);
    if (found == 0) return VB_ERR_TYPE;
    P(a) = found;
    own_release_reference(o);
    return 0;
}

/* IDispatch of the object of an ActiveX designer that has only the events of its class, for the field of the object that it is
   a part of. 0 for any other object */
static vb_ptr own_query_part(vb_ptr o, const vb_class *c)
{
    /* its first interface is the only one that knows nothing of the whole object */
    vb_ptr dispatch = own_query(o, id_dispatch), whole = dispatch == 0 ? 0 : own_query_whole(dispatch);
    vb_i4 r = 0;
    if (whole != 0) {
        const vb_class *w = CLASS(O_TYPE(whole));
        if (w->object_field != 0) {
            vb_i4 t = w->fields[w->object_field - 1].type;
            if (t >= VB_FIRST_TYPE) r = (CLASS(t)->kind == C_SINK ? CLASS(CLASS(t)->element) : CLASS(t)) == c;
        }
        own_release_reference(whole);
    }
    if (r) return dispatch;
    own_release_reference(dispatch);
    return 0;
}

/* the object in the slot becomes one of the class, which can be the one that VB_Base names, or gives its interface */
static vb_i4 x_cast(vb_ptr a, vb_i4 t)
{
    vb_ptr o = own_whole(P(a)), found = o, other;
    const vb_class *c;
    if (o == 0) return 0;
    if (t < VB_FIRST_TYPE) return own_replace(a, own_query(o, id_dispatch));
    c = CLASS(t);
    if (c->kind == C_SINK) c = CLASS(c->element);
    if (!own_is_own(o)) {
#ifdef VB_THREADS
        if (c->kind == C_CLASS && own_is_instance(o, t)) return own_replace(a, own_query(o, id_dispatch));
#endif
        if (c->interface_id != 0) {
            other = own_query(o, c->interface_id);
            return own_replace(a, other != 0 ? other : own_query_part(o, c));
        }
        if (own_is_instance(o, t)) return 0;
        if ((other = own_query_whole(o)) == 0) {
#ifdef VB_TABLES
            /* machine code of the program can make an object that has the table of any class */
            static const vb_i4 id_any_class[4] = {0x5A1E8B0C, 0x4F2A7D43, 0x3E0C669B, 0x04A2D791};
            if (c->table != 0) return own_replace(a, own_query(o, id_any_class));
#endif
            return VB_ERR_TYPE;
        }
        own_replace(a, other);
        return x_cast(a, t);
    }
    while (found != 0 && !own_is_instance(found, t)) found = own_base(found);
    if (c->kind == C_EXTERNAL && c->interface_id != 0) {
        /* the object of a library knows it better than the base */
        if (found != o && (other = own_query(own_library_object(o), c->interface_id)) != 0) return own_replace(a, other);
        if (found != 0) return own_replace(a, own_query(found, c->interface_id));
    }
    if (found == 0) return VB_ERR_TYPE;
    if (found != P(a)) {
        own_add_reference(found);
        own_replace(a, found);
    }
    return 0;
}

static vb_i4 x_type_of(vb_ptr a, vb_i4 t)
{
    vb_ptr o = P(a);
    vb_i4 r = o != 0 && own_is_kind(o, t);
    P(a) = 0;
    own_release_reference(o);
    I4(a) = -r;
    return o == 0 ? VB_ERR_NOTHING : 0;
}

/* a Variant without an object is of no class */
static vb_i4 x_type_of_var(vb_ptr a, vb_i4 t)
{
    if (VT(a) & 0x4000) {
        VB_ALIGN vb_i4 v[VB_VARIANT / 4];
        own_load_var((vb_ptr)v, a);
        MOVE(a, (vb_ptr)v)
    }
    if (VT(a) != 9 && VT(a) != 13) {
        own_release_var(a);
        return 0;
    }
    P(a) = P(a + 8);
    return x_type_of(a, t);
}

#ifdef VB_HOST
/* controls that VB6 has compiled call the methods of a form or of a user control by their places in its table. There is a
   method for each of them that returns an error. It removes the arguments, which have a size of 8 unless it is in a list */
#define DEFAULT_METHODS 226
#define DEFAULT_METHOD(n) typedef struct { vb_i4 v[(n) / 4]; } default_size_##n; \
    static vb_i4 VB_CALL default_##n(default_size_##n arguments) { return (vb_i4)0x80004001; }
DEFAULT_METHOD(4)
DEFAULT_METHOD(8)
DEFAULT_METHOD(12)
DEFAULT_METHOD(16)
DEFAULT_METHOD(20)
DEFAULT_METHOD(28)
DEFAULT_METHOD(36)
DEFAULT_METHOD(44)
DEFAULT_METHOD(56)
DEFAULT_METHOD(72)
DEFAULT_METHOD(128)
static const vb_u1 default_form[][2] = {{168, 4}, {169, 56}, {170, 4}, {171, 20}, {172, 36}, {173, 4}, {174, 4}, {175, 72}, {176, 36}, {177, 4}, {178, 28}, {179, 128}, {180, 16}, {181, 20}, {182, 72}, {183, 44}, {184, 44}, {185, 12}, {186, 12}, {187, 4}, {188, 4}, {189, 4}, {0, 0}};
static const vb_u1 default_control[][2] = {{174, 12}, {175, 12}, {206, 4}, {208, 4}, {213, 72}, {214, 36}, {215, 4}, {216, 28}, {217, 128}, {218, 16}, {219, 20}, {220, 72}, {221, 44}, {222, 44}, {223, 12}, {224, 12}, {226, 4}, {227, 4}, {228, 20}, {229, 12}, {230, 12}, {231, 44}, {232, 20}, {0, 0}};
/* the interface _Form of VB6 */
static const vb_i4 id_form[4] = {0x33AD4F39, 0x11CF6699, (vb_i4)0xAA000CB7, (vb_i4)0x93D36000};
VB_SHARE void *vb_form_table[7 + DEFAULT_METHODS];
VB_SHARE void *vb_control_table[7 + DEFAULT_METHODS];

static void *own_find_default(const vb_u1 sizes[][2], vb_i4 place)
{
    vb_i4 n = 8;
    for (; (*sizes)[0] != 0; sizes++) if ((*sizes)[0] == place) n = (*sizes)[1];
    switch (n) {
    case 4: return (void *)default_4;
    case 12: return (void *)default_12;
    case 16: return (void *)default_16;
    case 20: return (void *)default_20;
    case 28: return (void *)default_28;
    case 36: return (void *)default_36;
    case 44: return (void *)default_44;
    case 56: return (void *)default_56;
    case 72: return (void *)default_72;
    case 128: return (void *)default_128;
    }
    return (void *)default_8;
}

static vb_ptr own_find_table(const vb_class *start)
{
    const vb_class *c = start;
    vb_ptr found = 0;
    vb_i4 i;
    if (vb_control_table[0] == 0) {
        for (i = 6 + DEFAULT_METHODS; i >= 0; i--) {
            vb_form_table[i] = i < 7 ? vb_object_table[i] : own_find_default(default_form, i);
            vb_control_table[i] = i < 7 ? vb_object_table[i] : own_find_default(default_control, i);
        }
    }
    for (; found == 0; c = CLASS(c->fields[c->base_field - 1].type)) {
        if (c->class_id != 0 && own_same_id((vb_ptr)c->class_id, id_form)) found = (vb_ptr)vb_form_table;
        else if (c->base_field == 0 || KIND(c->fields[c->base_field - 1].type) != K_OBJECT) found = (vb_ptr)vb_control_table;
        if (found != 0) break;
    }
#ifdef VB_TABLES
    if (start->table != 0) {
        /* the table of a form or a user control has free places for them */
        for (i = 7; i < 7 + DEFAULT_METHODS && i < 7 + start->table_base; i++) start->table[i] = ((void **)found)[i];
        return (vb_ptr)start->table;
    }
#endif
    return found;
}
#endif

/* an error in Class_Initialize releases the new object, which then has no Class_Terminate */
static const vb_i4 own_new_values[] = {T_OBJ, 0, -1};
static const vb_plan own_new_plan = {sizeof(vb_frame), 0, own_new_values, 0, 0};

static vb_i4 own_create(vb_i4 t, vb_ptr *r)
{
    const vb_class *c = CLASS(t);
    vb_ptr o;
    vb_i4 i, h;
    *r = 0;
    if (c->kind == C_EXTERNAL) {
        if (c->class_id == 0) return VB_ERR_CREATE;
        h = f_CoCreateInstance((vb_ptr)c->class_id, 0, 5, (vb_ptr)c->interface_id, (vb_ptr)r);
        return h == 0 ? 0 : VB_ERR_CREATE;
    }
#ifdef VB_THREADS
    if (c->project != 0 && !(LOCAL(projects)[c->project >> 5 & 7] >> (c->project & 31) & 1)) own_start_project(c->project);
#endif
    o = NEW(O_HEADER + c->size);
    if (o == 0) return VB_ERR_MEMORY;
#ifdef VB_HOST
    P(o) = c->shared != 0 ? (vb_ptr)c->shared->methods : own_find_table(c);
#elif defined(VB_TABLES)
    P(o) = c->shared != 0 ? (vb_ptr)c->shared->methods : c->table != 0 ? (vb_ptr)c->table : (vb_ptr)vb_object_table;
#else
    P(o) = c->shared != 0 ? (vb_ptr)c->shared->methods : (vb_ptr)vb_object_table;
#endif
    O_REFERENCES(o) = 1;
    O_TYPE(o) = t;
#ifdef VB_LIBRARY
    O_THREAD(o) = vb_thread;
#endif
    for (i = 1; i <= c->field_count; i++) {
        if (own_has_memory(c->fields[i - 1].type)) P(FIELD(o, c, i)) = own_allocate(c->fields[i - 1].type);
    }
    if (c->start != 0) {
        struct { vb_frame f; vb_ptr o; } x;
        x.f.previous = vb_frames;
        x.f.plan = &own_new_plan;
        x.f.position = 0;
        x.o = o;
        vb_frames = &x.f;
        O_ENDED(o) |= O_ENDING;
        c->start->entry((vb_ptr)&x.o, 0);
        O_ENDED(o) &= ~O_ENDING;
        vb_frames = x.f.previous;
    }
    *r = o;
    return 0;
}

static vb_i4 x_new(vb_ptr a, vb_i4 t)
{
    return own_create(t, (vb_ptr *)a);
}

/* the address of a variable As New is in the slot */
static vb_i4 x_ensure(vb_ptr a, vb_i4 t)
{
    vb_ptr o, v = P(a);
    vb_i4 e;
    if (P(v) != 0) return 0;
    if ((e = own_create(t, &o)) != 0) return e;
    if (KIND(t) == K_SINK) return VB_ERR_CREATE;
    P(v) = o;
    return 0;
}

/* the code of a method of a class that others implement */
static vb_i4 own_find_code(vb_ptr o, vb_i4 number, vb_ptr *code)
{
    const vb_procedure *q;
    if (o == 0) return VB_ERR_NOTHING;
    if (!own_is_own(o) || (q = own_find_virtual(CLASS(O_TYPE(o)), number)) == 0) return VB_ERR_MEMBER;
    *code = q->code;
    return 0;
}

/* arguments of calls by name */
static void own_load_default(vb_ptr a, const vb_param *q)
{
    I4(a) = 0;
    I4(a + 4) = 0;
    if (q->value != 0) {
        I4(a) = q->value->type;
        if (q->value->type == 8) P(a + 8) = vb_copy(q->value->text);
        else COPY_BYTES(a + 8, q->value->bits, 8);
    } else if (own_slot(q->type) == T_VAR) {
        I4(a) = 10;
        I4(a + 8) = (vb_i4)0x80020004;
    } else if (own_slot(q->type) == T_OBJ) {
        I4(a) = 9;
        P(a + 8) = 0;
    }
}

/* the Variant is the missing argument, or refers to it */
static vb_i4 own_is_left_out(vb_ptr a)
{
    a = vb_target(a);
    return VT(a) == 10 && I4(a + 8) == (vb_i4)0x80020004;
}

/* the variable with the array of a Variant, 0 if it has none */
static vb_ptr own_find_array(vb_ptr a)
{
    a = vb_target(a);
    if ((VT(a) & 0x2000) == 0) return 0;
    return VT(a) & 0x4000 ? P(a + 8) : a + 8;
}

/* the value in the slot becomes a Variant. An object whose interface can be without IDispatch is asked for it */
static void own_make_variant(vb_ptr a, vb_i4 t)
{
    vb_ptr o = P(a), d;
    x_conv(a, t, T_VAR);
    if (KIND(t) != K_OBJECT || !CLASS(t)->is_direct || o == 0) return;
    if ((d = own_query(o, id_dispatch)) != 0) {
        own_release_reference(o);
        P(a + 8) = d;
    } else {
        I4(a) = 13;
    }
}

/* a Variant in the slot becomes a value for a parameter or a field */
static vb_i4 own_take_value(vb_ptr a, vb_i4 t)
{
    vb_i4 e;
    if (own_slot(t) == T_VAR) {
        if (VT(a) & 0x4000) {
            VB_ALIGN vb_i4 v[VB_VARIANT / 4];
            own_load_var((vb_ptr)v, a);
            MOVE(a, (vb_ptr)v)
        }
        return 0;
    }
    if ((e = own_conv_var(a, own_slot(t))) != 0) return e;
    if (KIND(t) == K_OBJECT && (e = x_cast(a, t)) != 0) {
        own_release_reference(P(a));
        P(a) = 0;
    }
    return e;
}

/* the value for a parameter goes to the slot a. The one for ByRef stays in its holder */
static vb_i4 own_push_argument(const vb_param *q, vb_ptr holder, vb_ptr a)
{
    vb_i4 t = own_slot(q->type), e;
    vb_ptr v;
    I4(a) = 0;
    P(a) = 0;
    if (t == T_REC) return VB_ERR_TYPE;
    if (t == T_ARR) {
        if ((v = own_find_array(holder)) == 0) return VB_ERR_TYPE;
        if (P(v) != 0 && own_slot(own_element(P(v))) != own_slot(TYPE(q->type).element)) return VB_ERR_TYPE;
        P(a) = v;
        return 0;
    }
    if (!(q->flags & F_BYREF)) {
        own_load_var(a, holder);
        if ((e = own_take_value(a, q->type)) != 0) P(a) = 0;
        return e;
    }
    if (t == T_VAR) {
        P(a) = vb_target(holder);
        return 0;
    }
    if (VT(holder) == (0x4000 | own_kind(q->type))) {
        v = P(holder + 8);
        if (KIND(q->type) != K_OBJECT || P(v) == 0 || own_is_instance(P(v), q->type)) {
            P(a) = v;
            return 0;
        }
    }
    own_load_var(a, holder);
    if ((e = own_take_value(a, q->type)) != 0) {
        P(a) = 0;
        return e;
    }
    own_release_var(holder);
    I4(holder) = own_kind(q->type);
    I4(holder + 4) = 0;
    I8(holder + 8) = I8(a);
    P(a) = holder + 8;
    return 0;
}

/* calls a procedure with the Variants in the n slots after args. A property gets its value as the last one. The result is
   a Variant */
static vb_i4 own_invoke_procedure(const vb_procedure *q, vb_ptr self, const vb_call_name *call, vb_ptr args, vb_i4 n, vb_ptr index, vb_ptr r)
{
    vb_i4 shift = self != 0, first = shift + (index != 0), params = q->count - first, rest = 0, values = 0, named = call->named_count, spares = 0, i, j, e = 0;
    const vb_param *p = q->params + first - 1;
    SLOTS(spare, MAX_ARGUMENTS + 2);
    SLOTS(slots, MAX_ARGUMENTS + 3);
    SLOTS(result, 1);
    vb_ptr holders[MAX_ARGUMENTS + 1], top = (vb_ptr)spare, b;
    if (params > MAX_ARGUMENTS) return VB_ERR_ARGUMENTS;
    for (i = params; i > 0 && rest == 0; i--) {
        if (p[i].flags & F_REST) rest = i;
    }
    if (rest != 0) {
        if (named > 0) return VB_ERR_NO_NAMED;
    } else if (n > params) {
        return VB_ERR_ARGUMENTS;
    }
    if (call->kind & (M_LET | M_SET) && n > 0) values = 1;
    for (i = 0; i <= params; i++) holders[i] = 0;
    for (i = 1; i <= n - named; i++) {
        vb_ptr a = args + i * VB_SLOT;
        if (i > n - values) holders[params] = a;
        else if ((rest == 0 || i < rest) && !own_is_left_out(a)) holders[i] = a;
    }
    for (; i <= n; i++) {
        vb_ptr name = call->named[i - n + named - 1];
        for (j = 1; j <= params && !own_same_text(p[j].name, name); j++) { }
        if (j > params || holders[j] != 0) return VB_ERR_NAME;
        holders[j] = args + i * VB_SLOT;
    }
    if (rest != 0) {
        /* the arguments become an array of Variant that refers to nothing */
        vb_i4 bounds[2];
        vb_ptr v;
        bounds[0] = 0;
        bounds[1] = n - values - rest;
        if (bounds[1] < -1) bounds[1] = -1;
        if ((e = own_new_array(T_VAR, bounds, 1, &v)) != 0) return e;
        for (i = 0; i <= bounds[1]; i++) {
            vb_ptr a = args + (rest + i) * VB_SLOT;
            MOVE(A_DATA(v) + i * VB_VARIANT, a)
            I4(a) = 0;
        }
        b = top + spares++ * VB_SLOT;
        I4(b) = 0x200C;
        I4(b + 4) = 0;
        P(b + 8) = v;
        holders[rest] = b;
    }
    for (i = 1; i <= params; i++) {
        if (holders[i] != 0) continue;
        if (!(p[i].flags & F_OPTIONAL)) {
            e = VB_ERR_OPTIONAL;
            break;
        }
        b = top + spares++ * VB_SLOT;
        own_load_default(b, &p[i]);
        holders[i] = b;
    }
    b = (vb_ptr)slots;
    if (e == 0) {
        if (self != 0) P(b) = self;
        if (index != 0) {
            if (q->params[shift].flags & F_BYREF) P(b + shift * VB_SLOT) = index;
            else I4(b + shift * VB_SLOT) = I4(index);
        }
        for (i = 1; i <= params && e == 0; i++) e = own_push_argument(&p[i], holders[i], b + (first + i - 1) * VB_SLOT);
        if (e != 0) {
            i--;
            if (call->place != 0) *call->place = holders[i] >= args && holders[i] <= args + n * VB_SLOT ? n - (vb_i4)((holders[i] - args) / VB_SLOT) : PLACE_UNKNOWN;
        } else {
            vb_ptr s = (vb_ptr)result;
            if (call->place != 0) *call->place = PLACE_NONE;
            e = own_run(q, b, s);
            if (e == 0) {
                if (q->result < 0) {
                    I4(s) = 0;
                    I4(s + 4) = 0;
                } else if (own_slot(q->result) == T_REC) {
                    own_release(q->result, s);
                    e = VB_ERR_TYPE;
                } else {
                    own_make_variant(s, q->result);
                }
                if (e == 0) {
                    if (r != 0) MOVE(r, s)
                    else own_release_var(s);
                }
            }
        }
        for (j = 1; j < i; j++) {
            if (!(p[j].flags & F_BYREF)) own_release(own_slot(p[j].type), b + (first + j - 1) * VB_SLOT);
        }
    }
    for (i = 0; i < spares; i++) own_release_var(top + i * VB_SLOT);
    return e;
}

/* Err gets what another object says about its error */
static vb_i4 own_take_exception(vb_exception *info)
{
    vb_i4 e = info->code;
    /* as in VB6 only the numbers of Visual Basic become short */
    if (e == 0) e = ((vb_u4)info->result >> 16) == 0x800A ? info->result & 0xFFFF : info->result;
    if (info->fill != 0) {
        /* the object makes its texts only when somebody needs them */
        ((vb_i4 (VB_CALL *)(vb_exception *))info->fill)(info);
        if (info->description == 0) info->description = f_SysAllocStringByteLen(0, 0);
    }
    own_clear_error();
    vb_err.number = e;
    vb_err.description = info->description;
    vb_err.source = info->source;
    vb_err.help_file = info->help_file;
    vb_err.help_context = info->help_context;
    vb_err.raised = 1;
    return e;
}

/* calls IDispatch.Invoke of an object from outside. As in VB6, an access violation in it that it does not handle itself is an
   error. It can come from a procedure of the program that the object has called. For x64 this would need tables */
static vb_i4 own_invoke(vb_ptr o, vb_i4 id, vb_i4 kind, vb_params *params, vb_ptr r, vb_exception *info)
{
    static const vb_i4 none[4];
    vb_i4 bad = 0;
    return VB_METHOD(o, 6, (vb_ptr, vb_i4, vb_ptr, vb_i4, vb_i4, vb_ptr, vb_ptr, vb_ptr, vb_ptr))(o, id, (vb_ptr)none, VB_LOCALE, kind, (vb_ptr)params, r, (vb_ptr)info, (vb_ptr)&bad);
}

#ifdef _WIN64
#define own_invoke_outside own_invoke
#else
#if defined(_MSC_VER) && !defined(__clang__)
unsigned long __readfsdword(unsigned long offset);
void __writefsdword(unsigned long offset, unsigned long value);
#pragma intrinsic(__readfsdword, __writefsdword)
#define VB_GET_CHAIN(x) x = (vb_ptr)__readfsdword(0);
#define VB_SET_CHAIN(x) __writefsdword(0, x);
#else
#define VB_GET_CHAIN(x) __asm__ volatile("movl %%fs:0, %0" : "=r"(x));
#define VB_SET_CHAIN(x) __asm__ volatile("movl %0, %%fs:0" : : "r"((vb_ptr)(x)) : "memory");
#endif

/* Windows knows the first two parts */
typedef struct {
    vb_ptr next;
    vb_ptr handler;
    vb_handler c;
} vb_guard;

static vb_i4 VB_CDECL own_guard_call(vb_ptr record, vb_guard *g, vb_ptr context, vb_ptr dispatcher)
{
    /* RtlUnwind does not keep the registers */
    vb_guard *volatile keep = g;
    if (I4(record) != (vb_i4)0xC0000005 || I4(record + 4) & 6) return 1;
    f_RtlUnwind((vb_ptr)g, 0, record, 0);
    g = keep;
    while (vb_frames != &g->c.f) {
        vb_frame *f = vb_frames;
        const vb_i4 *v = f->plan->values;
        vb_frames = f->previous;
        for (; v != 0 && v[0] >= 0; v += 2) own_release_value(v[0], (vb_ptr)f + f->plan->size + v[1]);
    }
    own_jump(g->c.registers);
    return 1;
}

static vb_i4 own_invoke_outside(vb_ptr o, vb_i4 id, vb_i4 kind, vb_params *params, vb_ptr r, vb_exception *info)
{
    vb_guard g;
    vb_i4 h;
    VB_GET_CHAIN(g.next)
    g.handler = (vb_ptr)own_guard_call;
    VB_CATCH(g.c)
    if (own_enter(g.c.registers)) {
        static const char text[] = "Access violation in an object of another program";
        vb_i4 i;
        own_zero((vb_ptr)info, sizeof(vb_exception));
        info->result = (vb_i4)0x80010108;
        info->description = f_SysAllocStringByteLen(0, 2 * (sizeof(text) - 1));
        for (i = 0; text[i] != 0; i++) VT(info->description + i * 2) = (vb_u2)text[i];
        h = (vb_i4)0x80020009;
    } else {
        VB_SET_CHAIN(&g)
        h = own_invoke(o, id, kind, params, r, info);
    }
    VB_SET_CHAIN(g.next)
    VB_LEAVE(g.c)
    return h;
}
#endif

/* IDispatch.Invoke of an object. The last argument comes first, and the names have their numbers after the one of the
   member */
static vb_i4 own_dispatch(vb_ptr o, vb_i4 kind, vb_ptr args, vb_i4 n, const vb_i4 *ids, vb_i4 named, vb_ptr r)
{
    vb_i4 names[MAX_ARGUMENTS], put = -3, h, i;
    vb_params params;
    vb_exception info;
    own_zero((vb_ptr)&info, sizeof(info));
    own_zero((vb_ptr)&params, sizeof(params));
    for (i = 0; i < n; i++) {
        /* not all objects expect an empty text without an address */
        if (VT(args + i * VB_VARIANT) == 8 && P(args + i * VB_VARIANT + 8) == 0) P(args + i * VB_VARIANT + 8) = f_SysAllocStringByteLen(0, 0);
    }
    for (i = 1; i <= named; i++) names[named - i] = ids[i];
    params.args = args;
    params.count = n;
    params.named_count = named;
    params.named = (vb_ptr)names;
    if (kind == M_LET || kind == M_SET) {
        params.named_count = 1;
        params.named = (vb_ptr)&put;
    } else if (kind == M_METHOD) {
        kind = M_METHOD | M_GET;
    }
    I4(r) = 0;
    h = own_is_own(o) ? own_invoke(o, ids[0], kind, &params, r, &info) : own_invoke_outside(o, ids[0], kind, &params, r, &info);
    if ((vb_u4)h == 0x80020009u) return own_take_exception(&info);
    return own_automation_error(h);
}

/* an object is replaced by the value of its default member. One without IDispatch stays */
static vb_i4 own_value(vb_ptr a)
{
    static const vb_i4 member[1] = {0};
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_ptr o, d;
    vb_i4 e;
    if (VT(a) & 0x4000) {
        r[0] = 0;
        own_load_var((vb_ptr)r, a);
        MOVE(a, (vb_ptr)r)
    }
    if (VT(a) != 9 && VT(a) != 13) return 0;
    if ((o = P(a + 8)) == 0) return VB_ERR_NOTHING;
    if ((d = own_query_members(own_find_owner(o, 0, 0, M_METHOD | M_GET))) == 0) return 0;
    e = own_dispatch(d, M_METHOD, 0, 0, member, 0, (vb_ptr)r);
    own_release_reference(d);
    if (e != 0) return e;
    own_release_var(a);
    own_load_var(a, (vb_ptr)r);
    own_release_var((vb_ptr)r);
    return 0;
}

/* For Each with an object that is an enumerator or gives one */
static vb_i4 own_get_enumerator(vb_ptr o, vb_ptr *r)
{
    static const vb_i4 member[1] = {-4};
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    vb_ptr d;
    vb_i4 e;
    if ((*r = own_query(o, id_enum)) != 0) return 0;
    if ((d = own_query(o, id_dispatch)) == 0) return VB_ERR_MEMBER;
    e = own_dispatch(d, M_METHOD, 0, 0, member, 0, (vb_ptr)v);
    own_release_reference(d);
    /* the controls of a form */
    if (e == VB_ERR_MEMBER && own_base(o) != 0) return own_get_enumerator(own_base(o), r);
    if (e != 0) return e;
    if ((VT(v) == 9 || VT(v) == 13) && P(v + 2) != 0) *r = own_query(P(v + 2), id_enum);
    own_release_var((vb_ptr)v);
    return *r == 0 ? VB_ERR_MEMBER : 0;
}

static vb_i4 own_late(vb_i4 op, const vb_call_name *call, vb_ptr b);

/* an element of the array in a Variant as a Variant that refers to it, when the array has a variable */
static vb_i4 own_late_reference(vb_ptr b, vb_i4 n)
{
    vb_ptr element;
    vb_i4 t, e;
    if (!(VT(b) & 0x4000)) return x_late_index(b, n);
    if ((e = own_find_element(b, n, &element, &t)) != 0) return e;
    I4(b) = 0x4000 | own_kind(t);
    I4(b + 4) = 0;
    P(b + 8) = element;
    return 0;
}

/* the object in the slot b is called through IDispatch, and the result takes its place */
static vb_i4 own_invoke_object(const vb_call_name *call, vb_ptr b)
{
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr o = P(vb_target(b) + 8), args = (vb_ptr)slots, names[MAX_ARGUMENTS + 1];
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 ids[MAX_ARGUMENTS + 1], i, e = 0, n = call->count;
    if (VT(vb_target(b)) & 0x4000) return VB_ERR_OBJECT;
    /* another interface of the same object can have other members */
    if (VT(vb_target(b)) == 9) own_add_reference(o);
    else o = own_query_members(o);
    if (o == 0) return VB_ERR_OBJECT;
    names[0] = call->name;
    for (i = 1; i <= call->named_count; i++) names[i] = call->named[i - 1];
    ids[0] = 0;
    if (own_is_newenum(call->name, VB_SIZE(call->name) >> 1)) ids[0] = -4;
    else if (VB_SIZE(call->name) != 0) e = own_automation_error(own_find_names(o, names, call->named_count + 1, ids));
    if (e == 0) {
        for (i = 0; i < n; i++) {
            MOVE(args + i * VB_VARIANT, b + (n - i) * VB_SLOT)
            I4(b + (n - i) * VB_SLOT) = 0;
        }
        e = own_dispatch(o, call->kind, args, n, ids, call->named_count, (vb_ptr)r);
        for (i = 0; i < n; i++) own_release_var(args + i * VB_VARIANT);
    }
    own_release_reference(o);
    if (e == 0) {
        own_release_var(b);
        MOVE(b, (vb_ptr)r)
    }
    return e;
}

static vb_i4 own_fail_element(vb_i4 i)
{
    char text[60] = "Control array element '";
    char digits[12];
    const char *end = "' doesn't exist";
    vb_i4 n = 23, k = 0;
    vb_u4 m = i < 0 ? 0 - (vb_u4)i : (vb_u4)i;
    if (i < 0) text[n++] = '-';
    do {
        digits[k++] = (char)('0' + m % 10);
        m /= 10;
    } while (m != 0);
    while (k > 0) text[n++] = digits[--k];
    for (k = 0; end[k] != 0; k++) text[n++] = end[k];
    text[n] = 0;
    return own_fail_text(340, text);
}

/* a control of a control array, such as oForm.cmdItem(1) with an oForm As Object. A value to store is for its default member */
static vb_i4 own_use_control_array(vb_i4 op, const vb_call_name *call, vb_ptr v, vb_ptr b)
{
    vb_call_name part = *call;
    SLOTS(slots, 2);
    vb_ptr top = (vb_ptr)slots;
    vb_i4 e, i;
    MOVE(top, v)
    if (call->count != (op == 2 ? 2 : 1)) {
        own_release_var(top);
        return VB_ERR_ARGUMENTS;
    }
    MOVE(top + VB_SLOT, b + VB_SLOT)
    I4(b + VB_SLOT) = 0;
    if ((e = own_conv_var(top + VB_SLOT, T_LONG)) == 0) {
        i = I4(top + VB_SLOT);
        x_conv(top + VB_SLOT, T_LONG, T_VAR);
        e = x_late_index(top, 1);
        if (e == 9 || (e == 0 && (VT(top) == 9 || VT(top) == 13) && P(top + 8) == 0)) e = own_fail_element(i);
    }
    own_release_var(top + VB_SLOT);
    if (e != 0) {
        own_release_var(top);
        return e;
    }
    own_release_var(b);
    MOVE(b, top)
    if (op != 2) return 0;
    MOVE(b + VB_SLOT, b + 2 * VB_SLOT)
    I4(b + 2 * VB_SLOT) = 0;
    part.name = 0;
    part.interface_name = 0;
    part.count = 1;
    return own_late(op, &part, b);
}

/* the member has no parameters, so the arguments are for the default member of the object that it gives */
static vb_i4 own_use_result(vb_i4 op, const vb_call_name *call, vb_ptr o, vb_ptr b)
{
    vb_call_name part = *call;
    SLOTS(slots, 1);
    vb_ptr top = (vb_ptr)slots;
    vb_i4 e;
    if (VB_SIZE(call->name) == 0 && call->is_default || call->named_count > 0) return VB_ERR_ARGUMENTS;
    part.kind = call->kind == M_GET ? M_GET : M_METHOD | M_GET;
    part.count = 0;
    I4(top) = 9;
    I4(top + 4) = 0;
    P(top + 8) = o;
    own_add_reference(o);
    e = own_late(0, &part, top);
    if (e != 0) {
        own_release_var(top);
        vb_err.raised = vb_err.number == e;
    } else if (VT(vb_target(top)) == 0x2009 || VT(vb_target(top)) == 0x200D) {
        return own_use_control_array(op, call, top, b);
    } else if (VT(vb_target(top)) != 9 && VT(vb_target(top)) != 13) {
        own_release_var(top);
        e = VB_ERR_NO_RESULT;
    } else if (P(vb_target(top) + 8) == 0) {
        e = VB_ERR_MEMBER;
    } else {
        own_release_var(b);
        MOVE(b, top)
        part = *call;
        part.name = 0;
        part.interface_name = 0;
        part.is_default = 1;
        return own_late(op, &part, b);
    }
    return e;
}

/* oForm.Controls("txtName") = "text" when there is no Property Let: the value is for the default member of the object that the
   property gives */
static vb_i4 own_store_in_result(const vb_call_name *call, vb_ptr b)
{
    vb_call_name part = *call;
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr top = (vb_ptr)slots;
    vb_i4 n = call->count, i, e;
    for (i = 0; i < n; i++) {
        MOVE(top + i * VB_SLOT, b + i * VB_SLOT)
        I4(b + i * VB_SLOT) = 0;
    }
    part.kind = M_METHOD | M_GET;
    part.count = n - 1;
    e = own_late(0, &part, top);
    if (e != 0) {
        for (i = 0; i < n; i++) own_release_var(top + i * VB_SLOT);
        vb_err.raised = vb_err.number == e;
        return e;
    }
    MOVE(b, top)
    MOVE(b + VB_SLOT, b + n * VB_SLOT)
    I4(b + n * VB_SLOT) = 0;
    part = *call;
    part.name = 0;
    part.interface_name = 0;
    part.count = 1;
    return own_late(2, &part, b);
}

/* a member of an object of the program. op is 2 when the last argument is a value to store */
static vb_i4 own_call_member(vb_i4 op, const vb_call_name *call, vb_ptr o, vb_ptr b)
{
    vb_i4 kinds = call->kind, length = VB_SIZE(call->name) >> 1, i = 0, f = 0, e, n = call->count;
    const vb_class *c;
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    SLOTS(slots, 1);
    vb_ptr last = b + n * VB_SLOT, top = (vb_ptr)slots;
    if (op != 2 && kinds != M_GET) kinds = M_METHOD | M_GET;
    o = own_find_owner(o, call->name, length, kinds);
    if (!own_is_own(o)) return VB_ERR_MEMBER;
    c = CLASS(O_TYPE(o));
    if (VB_SIZE(call->interface_name) != 0) i = own_find_implementation(c, call->interface_name, call->name, kinds);
    if (i == 0) f = own_find_field(c, call->name, length);
    if (i == 0 && f == 0) i = own_find_method(c, call->name, length, kinds);
    if (i == 0 && f == 0) i = own_find_implementation(c, 0, call->name, kinds);
    if (f != 0) {
        vb_i4 t = c->fields[f - 1].type;
        vb_ptr a = FIELD(o, c, f);
        if (own_slot(t) == T_REC) return VB_ERR_ARGUMENTS;
        if (n != (op == 2)) return own_use_result(op, call, o, b);
        if (op == 2 && call->kind == M_LET && own_slot(t) == T_OBJ && P(a) != 0) {
            /* a control without the name of its default member */
            vb_call_name part = *call;
            own_add_reference(P(a));
            own_release_var(b);
            I4(b) = 9;
            I4(b + 4) = 0;
            P(b + 8) = P(a);
            part.name = 0;
            part.interface_name = 0;
            return own_late(2, &part, b);
        }
        if (op == 2) {
            if (call->kind == M_LET && t == T_VAR && (VT(vb_target(last)) == 9 || VT(vb_target(last)) == 13) && P(vb_target(last) + 8) != 0) {
                /* without Set it is the value of the object */
                if ((e = own_value(last)) != 0) return e;
            }
            MOVE(top, last)
            I4(last) = 0;
            e = own_take_value(top, t);
            if (e != 0) return e;
            if (own_slot(t) == T_VAR) {
                own_release_var(a);
                MOVE(a, top)
            } else if (own_is_owned(t)) {
                vb_ptr old = P(a);
                P(a) = P(top);
                P(top) = old;
                own_release(own_slot(t), top);
            } else {
                COPY_BYTES(a, top, own_size(t));
            }
            own_release_var(b);
            return 0;
        }
        if (own_slot(t) == T_VAR) {
            own_load_var((vb_ptr)r, a);
        } else {
            vb_ptr v = (vb_ptr)r;
            I8(v) = 0;
            if (own_slot(t) == T_ARR) P(v) = own_copy_array(P(a));
            else own_copy(own_slot(t), a, v);
            if (own_slot(t) == T_BOOL || t == T_INT) I4(v) = I2(v);
            own_make_variant(v, t);
        }
        own_release_var(b);
        MOVE(b, (vb_ptr)r)
        return 0;
    }
    if (i == 0 && op == 2 && n > 1 && call->named_count == 0) {
        i = own_find_method(c, call->name, length, M_GET);
        if (i != 0 && c->methods[i - 1].procedure->count == n) return own_store_in_result(call, b);
        i = 0;
    }
    if (i == 0) return op == 2 && n > 1 ? own_use_result(op, call, o, b) : VB_ERR_MEMBER;
    if (c->methods[i - 1].procedure->count == 1 + (op == 2) && n >= c->methods[i - 1].procedure->count) return own_use_result(op, call, o, b);
    r[0] = 0;
    e = own_invoke_procedure(c->methods[i - 1].procedure, o, call, b, n, 0, (vb_ptr)r);
    if (e != 0) return e;
    for (i = 0; i <= n; i++) own_release_var(b + i * VB_SLOT);
    if (op == 2) own_release_var((vb_ptr)r);
    else MOVE(b, (vb_ptr)r)
    return 0;
}

/* a member of an interface that a class of the program implements */
static vb_i4 own_find_interface_method(const vb_class *c, vb_ptr name, vb_i4 length, vb_i4 kinds);
static const vb_member *own_find_link(vb_i4 t, vb_i4 type, const vb_member *m);
static vb_i4 own_find_part(vb_ptr names, vb_ptr name, vb_i4 length);
static vb_i4 own_call_view(vb_i4 op, const vb_call_name *call, vb_view *v, vb_ptr b)
{
    vb_call_name part = *call;
    const vb_class *c = CLASS(v->type);
    const vb_member *m;
    vb_ptr named[MAX_ARGUMENTS];
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 kinds = call->kind, i, k, e, n = call->count;
    if (op != 2 && kinds != M_GET) kinds = M_METHOD | M_GET;
    i = own_find_interface_method(c, call->name, VB_SIZE(call->name) >> 1, kinds);
    if (i == 0 || (m = own_find_link(O_TYPE(v->object), v->type, &c->methods[i - 1])) == 0 || m->procedure == 0) return VB_ERR_MEMBER;
    if (m->procedure->count == 1 + (op == 2) && n >= m->procedure->count) return own_use_result(op, call, (vb_ptr)v, b);
    for (k = 0; k < call->named_count; k++) {
        vb_i4 place = own_find_part(c->methods[i - 1].params, call->named[k], VB_SIZE(call->named[k]) >> 1) + 1;
        named[k] = place > 0 && place < m->procedure->count ? m->procedure->params[place].name : call->named[k];
    }
    part.named = named;
    r[0] = 0;
    e = own_invoke_procedure(m->procedure, v->object, &part, b, n, 0, (vb_ptr)r);
    if (e != 0) return e;
    for (i = 0; i <= n; i++) own_release_var(b + i * VB_SLOT);
    if (op == 2) own_release_var((vb_ptr)r);
    else MOVE(b, (vb_ptr)r)
    return 0;
}

/* op: 0 gives a value, 1 one that refers to the element if there is one, 2 stores the last argument. The object or the
   array is in the slot b under the arguments */
static vb_i4 x_load_fixed(vb_ptr a, vb_i4 t);
static vb_i4 x_store_fixed(vb_ptr a, vb_i4 t);

/* a field of a UDT in a Variant, or an element of an array in it */
static vb_i4 own_use_record(vb_i4 op, const vb_call_name *call, vb_ptr b)
{
    vb_ptr v = vb_target(b), info = P(v + 8 + VB_WORD), p = P(v + 8), last = b + call->count * VB_SLOT, w, r;
    vb_i4 t = VB_INFO(info)->type, n = call->count - (op == 2), count = TYPE(t).count, offset = 0, i, e;
    const vb_ptr *names = TYPE(VB_INFO(info)->type).names;
    SLOTS(slots, 2);
    r = (vb_ptr)slots;
    I4(r) = I4(r + 4) = 0;
    for (i = 1; i <= count; i++) {
        vb_ptr name = names[i];
        if (own_same_characters(name, VB_SIZE(name) >> 1, call->name, VB_SIZE(call->name) >> 1)) break;
    }
    if (i > count) return VB_ERR_FIELD;
    p += TYPE(t).list[2 * i - 1];
    t = TYPE(t).list[2 * i - 2];
    if (n > 0) {
        for (i = 1; i <= n; i++) {
            if ((e = own_conv_var(b + i * VB_SLOT, T_LONG)) != 0) return e;
            w = b + i * VB_SLOT;
            e = I4(w);
            I4(w) = 3;
            I4(w + 4) = 0;
            I4(w + 8) = e;
        }
        if (KIND(t) == K_FIXED) {
            if (TYPE(t).count != n) return VB_ERR_SUBSCRIPT;
            for (i = n - 1; i >= 0; i--) {
                vb_i4 size = TYPE(t).list[2 * i + 1] - TYPE(t).list[2 * i] + 1;
                vb_u4 x = (vb_u4)I4(b + (i + 1) * VB_SLOT + 8) - (vb_u4)TYPE(t).list[2 * i];
                if (x >= (vb_u4)size) return VB_ERR_SUBSCRIPT;
                offset = offset * size + x;
            }
        } else if (KIND(t) == K_ARRAY) {
            w = P(p);
            if (w == 0 || A_DIMS(w) != n) return VB_ERR_SUBSCRIPT;
            for (i = 0; i < n; i++) {
                vb_u4 x = (vb_u4)I4(b + (n - i) * VB_SLOT + 8) - (vb_u4)A_FIRST(w, i);
                if (x >= (vb_u4)A_COUNT(w, i)) return VB_ERR_SUBSCRIPT;
                offset = offset * A_COUNT(w, i) + x;
            }
            p = A_DATA(w);
        } else {
            return VB_ERR_ARGUMENTS;
        }
        t = TYPE(t).element;
        p += offset * own_size(t);
    }
    if (KIND(t) == K_FIXED) return VB_ERR_TYPE;
    if (op == 2) {
        if (KIND(t) == K_RECORD) {
            P(r) = last;
            if ((e = x_var_record(r, t)) != 0) return e;
            P(r + VB_SLOT) = p;
            if ((e = x_copy_record(r, t)) != 0) return e;
            own_release_var(last);
        } else if (KIND(t) == K_TEXT) {
            if ((e = own_conv_var(last, T_STR)) != 0) return e;
            P(r) = P(last);
            P(r + VB_SLOT) = p;
            I4(last) = 0;
            if ((e = x_store_fixed(r, t)) != 0) return e;
        } else {
            MOVE(r, last)
            I4(last) = 0;
            if ((e = own_take_value(r, t)) != 0) return e;
            if (own_slot(t) == T_VAR) {
                own_release_var(p);
                MOVE(p, r)
            } else {
                if (own_is_owned(t)) own_release(own_slot(t), p);
                COPY_BYTES(p, r, own_size(t));
            }
        }
    } else {
        if (KIND(t) == K_RECORD) {
            P(r) = p;
            if ((e = x_record_to_var(r, t)) != 0) return e;
        } else if (KIND(t) == K_TEXT) {
            P(r) = p;
            if ((e = x_load_fixed(r, t)) != 0) return e;
            own_make_variant(r, T_STR);
        } else if (own_slot(t) == T_VAR) {
            own_load_var(r, p);
        } else {
            I8(r) = 0;
            if (own_slot(t) == T_ARR) P(r) = own_copy_array(P(p));
            else own_copy(own_slot(t), p, r);
            if (own_slot(t) == T_BOOL || t == T_INT) I4(r) = I2(r);
            own_make_variant(r, t);
        }
        own_release_var(b);
        MOVE(b, r)
    }
    for (i = 1; i <= n; i++) own_release_var(b + i * VB_SLOT);
    if (op == 2) own_release_var(b);
    return 0;
}

static vb_i4 own_late(vb_i4 op, const vb_call_name *call, vb_ptr b)
{
    vb_ptr a = vb_target(b), o, other;
    vb_i4 kinds, n = call->count, i, e;
    if (VT(a) != 9 && VT(a) != 13 && VT(a) != 0x4009 && VT(a) != 0x400D) {
        if (VT(a) == 36 && VB_SIZE(call->name) != 0 && VB_INFO(P(a + 8 + VB_WORD))->table == vb_record_table) return own_use_record(op, call, b);
        if (VB_SIZE(call->name) != 0) return VB_ERR_OBJECT;
        if (op == 2) return x_late_store(b, n);
        if (op == 0) return x_late_index(b, n);
        return own_late_reference(b, n);
    }
    o = VT(a) & 0x4000 ? P(P(a + 8)) : P(a + 8);
    if (o == 0) return VB_ERR_NOTHING;
    if (VT(b) & 0x4000) {
        /* the slot gets the object itself */
        own_add_reference(o);
        I4(b) = VT(a) & 0xBFFF;
        I4(b + 4) = 0;
        P(b + 8) = o;
    }
    if (own_is_view(o)) return own_call_view(op, call, (vb_view *)o, b);
    if ((other = own_library_object(o)) != 0) {
        kinds = call->kind == M_METHOD ? M_METHOD | M_GET : call->kind;
        other = own_find_owner(o, call->name, VB_SIZE(call->name) >> 1, kinds);
        if (!own_is_own(other)) {
            own_add_reference(other);
            own_release_reference(o);
            I4(b) = 13;
            P(b + 8) = other;
            o = other;
        }
    }
    if (own_is_own(o)) return own_call_member(op, call, o, b);
    if ((e = own_invoke_object(call, b)) != 0) return e;
    for (i = 1; i <= n; i++) own_release_var(b + i * VB_SLOT);
    if (op == 2) own_release_var(b);
    return 0;
}

static vb_i4 x_late(vb_ptr b, vb_i4 op, const vb_call_name *call)
{
    return own_late(op, call, b);
}

/* the methods for others */
#define ID_FIELD 0x10000
#define ID_LEVEL 0x1000000
#define ID_EXTERNAL 0x40000000
#define vb_external_ids LOCAL(external_ids)
#define vb_external_count LOCAL(external_count)

static vb_i4 VB_CALL object_find_names(vb_ptr self, vb_ptr id, vb_ptr *names, vb_i4 n, vb_i4 locale, vb_i4 *r)
{
    vb_i4 length, kinds = M_METHOD | M_GET | M_LET | M_SET, level = 0, i, j, k, h;
    vb_ptr owner, o = self;
    const vb_class *c;
    if (n < 1) return (vb_i4)0x80004005;
    for (i = 0; i < n; i++) r[i] = -1;
    length = own_length(names[0]);
#ifdef VB_THREADS
    if (n == 1 && length == 19) {
        vb_u2 s[20];
        own_make_class_name(s);
        for (i = 0; i < 19 && VT(names[0] + i * 2) == s[i]; i++) { }
        if (i == 19) {
            r[0] = ID_CLASS | O_TYPE(self);
            return 0;
        }
    }
#endif
    owner = own_find_owner(self, names[0], length, kinds);
    if (!own_is_own(owner)) {
        h = own_find_names(owner, names, n, r);
        if (h == 0) {
            for (i = 0; i < vb_external_count && vb_external_ids[i] != r[0]; i++) { }
            if (i == 256) return (vb_i4)0x80020006;
            if (i == vb_external_count) vb_external_ids[vb_external_count++] = r[0];
            r[0] = ID_EXTERNAL + i;
        }
        return h;
    }
    while (o != owner) {
        level++;
        o = own_base(o);
    }
    c = CLASS(O_TYPE(o));
    k = own_find_method(c, names[0], length, kinds);
    if (k == 0) {
        k = own_find_field(c, names[0], length);
        if (k == 0 || n > 1) return (vb_i4)0x80020006;
        k += ID_FIELD;
    }
    for (i = 1; i < n; i++) {
        const vb_procedure *q = c->methods[k - 1].procedure;
        length = own_length(names[i]);
        for (j = 1; j < q->count && !own_same_characters(q->params[j].name, VB_SIZE(q->params[j].name) >> 1, names[i], length); j++) { }
        if (j == q->count) return (vb_i4)0x80020006;
        r[i] = j;
    }
    r[0] = k + level * ID_LEVEL;
    return 0;
}

/* the name of a member by its number, empty for the default one. 0 if there is none */
static vb_i4 own_member_name(const vb_class *c, vb_i4 id, vb_ptr *name)
{
    vb_i4 i;
    *name = 0;
    if (id == -4) {
        for (i = 0; i < c->method_count; i++) {
            if (c->methods[i].flags & F_ENUMERATOR) {
                *name = c->methods[i].name;
                return 1;
            }
        }
        if (c->base_field != 0 && KIND(c->fields[c->base_field - 1].type) == K_OBJECT) return own_member_name(CLASS(c->fields[c->base_field - 1].type), id, name);
    }
    if (id < 0) {
        for (i = 0; i < c->method_count; i++) {
            if (c->methods[i].id == id) {
                *name = c->methods[i].name;
                return 1;
            }
        }
        return 0;
    }
    if (id == 0) return 1;
    if (id > ID_FIELD && id <= ID_FIELD + c->field_count) *name = c->fields[id - ID_FIELD - 1].name;
    else if (id <= c->method_count) *name = c->methods[id - 1].name;
    return *name != 0;
}

/* what is in Err goes to the caller */
static void own_give_exception(vb_exception *info, vb_i4 e)
{
    vb_ptr text = 0;
    own_zero((vb_ptr)info, sizeof(vb_exception));
    own_set_error(e);
    info->result = e > 0 && e <= VB_MAX_ERROR ? (vb_i4)(0x800A0000u | e) : e;
    own_error_text((vb_ptr)&text);
    info->description = text;
    info->source = vb_copy(vb_err.source);
    info->help_file = vb_copy(vb_err.help_file);
    info->help_context = vb_err.help_context;
    vb_fault = 0;
    vb_err.raised = 0;
}

/* the HRESULT of a call that has failed. One that has not reached the code of the member says what is wrong with it */
static vb_i4 own_give_status(vb_i4 e, vb_i4 place, vb_exception *info, vb_i4 *bad)
{
    if (place != PLACE_NONE) {
        switch (e) {
        case VB_ERR_MEMBER: return (vb_i4)0x80020003;
        case VB_ERR_NAME: return (vb_i4)0x80020004;
        case VB_ERR_NO_NAMED: return (vb_i4)0x80020007;
        case VB_ERR_ARGUMENTS: return (vb_i4)0x8002000E;
        case VB_ERR_OPTIONAL: return (vb_i4)0x8002000F;
        case VB_ERR_TYPE: case VB_ERR_OVERFLOW:
            if (bad != 0 && place >= 0) *bad = place;
            return (vb_i4)(e == VB_ERR_TYPE ? 0x80020005u : 0x8002000Au);
        }
    }
    if (info != 0) own_give_exception(info, e);
    return (vb_i4)0x80020009;
}

/* what is in Err stays there after a call from outside that has failed, its caller tells the program about the error */
typedef struct { vb_i4 v[sizeof(vb_err) / 4]; } vb_kept_error;

static void own_keep_error(vb_kept_error *kept)
{
    COPY_BYTES((vb_ptr)kept, (vb_ptr)&vb_err, sizeof(vb_err));
    vb_err.source = vb_copy(vb_err.source);
    vb_err.description = vb_copy(vb_err.description);
    vb_err.help_file = vb_copy(vb_err.help_file);
}

static void own_drop_error(vb_kept_error *kept, vb_i4 restore)
{
    vb_kept_error now;
    if (restore) {
        own_clear_error();
        COPY_BYTES((vb_ptr)&vb_err, (vb_ptr)kept, sizeof(vb_err));
        return;
    }
    COPY_BYTES((vb_ptr)&now, (vb_ptr)&vb_err, sizeof(vb_err));
    COPY_BYTES((vb_ptr)&vb_err, (vb_ptr)kept, sizeof(vb_err));
    own_clear_error();
    COPY_BYTES((vb_ptr)&vb_err, (vb_ptr)&now, sizeof(vb_err));
}

static vb_i4 VB_CALL object_invoke(vb_ptr self, vb_i4 id, vb_ptr iid, vb_i4 locale, vb_i4 flags, vb_params *params, vb_ptr r, vb_exception *info, vb_i4 *bad)
{
    SLOTS(slots, MAX_ARGUMENTS + 2);
    vb_ptr o = self, b = (vb_ptr)slots, named[MAX_ARGUMENTS], library = own_library_object(self);
    vb_i4 e, i, n = params->count, op, place = PLACE_UNKNOWN;
    vb_call_name call;
    vb_kept_error kept;
#ifdef VB_LIBRARY
    if (O_THREAD(self) != f_GetCurrentThreadId()) return (vb_i4)0x8001010E;
#endif
    if (r != 0) I4(r) = 0;
    flags &= 0xFFFF;
    if (id == 0 && library != 0) {
        o = own_find_owner(self, 0, 0, M_METHOD | M_GET | M_LET | M_SET);
    } else if (id >= ID_EXTERNAL) {
        o = library;
        id = vb_external_ids[id - ID_EXTERNAL];
    } else {
        for (; id > ID_LEVEL; id -= ID_LEVEL) o = own_base(o);
    }
    if (o == 0) return (vb_i4)0x80020003;
    if (!own_is_own(o)) return VB_METHOD(o, 6, (vb_ptr, vb_i4, vb_ptr, vb_i4, vb_i4, vb_ptr, vb_ptr, vb_ptr, vb_ptr))(o, id, iid, locale, flags, (vb_ptr)params, r, (vb_ptr)info, (vb_ptr)bad);
    if (n > MAX_ARGUMENTS) return (vb_i4)0x8002000E;
    own_zero((vb_ptr)&call, sizeof(call));
    if (!own_member_name(CLASS(O_TYPE(o)), id, &call.name)) return (vb_i4)0x80020003;
    if (flags & M_METHOD) flags |= M_GET;
    call.kind = flags;
    call.count = n;
    call.place = &place;
    op = flags & (M_LET | M_SET) ? 2 : 0;
    if (op == 2) place = 0;
    if (op == 0 && params->named_count > 0) {
        i = own_find_method(CLASS(O_TYPE(o)), call.name, VB_SIZE(call.name) >> 1, flags);
        if (i == 0) return (vb_i4)0x80020003;
        call.named_count = params->named_count;
        call.named = named;
        for (e = 0; e < call.named_count; e++) {
            vb_i4 k = I4(params->named + e * 4);
            const vb_procedure *q = CLASS(O_TYPE(o))->methods[i - 1].procedure;
            named[call.named_count - 1 - e] = k > 0 && k < q->count ? q->params[k].name : 0;
        }
    }
    I4(b) = 9;
    I4(b + 4) = 0;
    P(b + 8) = o;
    own_add_reference(o);
    for (i = 1; i <= n; i++) {
        vb_ptr from = params->args + (n - i) * VB_VARIANT, to = b + i * VB_SLOT;
        if (VT(from) & 0x4000) MOVE(to, from)
        else own_load_var(to, from);
    }
    own_keep_error(&kept);
    e = own_call_member(op, &call, o, b);
    if (e == 0) {
        if (op == 0) {
            if (r != 0) MOVE(r, b)
            else own_release_var(b);
        }
    } else {
        for (i = 0; i <= n; i++) own_release_var(b + i * VB_SLOT);
    }
    if (e != 0) e = own_give_status(e, place, info, bad);
    own_drop_error(&kept, e != 0);
    return e;
}

#ifdef VB_PART
extern void *vb_object_table[7];
#else
VB_SHARE void *vb_object_table[7] = {(void *)object_query, (void *)object_add_reference, (void *)object_release, (void *)object_info_count, (void *)object_info, (void *)object_find_names, (void *)object_invoke};
#endif

/* events. A connection belongs to a variable and is known by its number, because handlers can make and end others */
typedef struct {
    vb_i4 serial;
    vb_i4 type;
    vb_ptr source;
    vb_ptr owner;
    vb_ptr variable;
    vb_i4 element;
    vb_i4 index;
    vb_ptr sink;
    vb_ptr point;
    vb_i4 cookie;
} vb_connection;
#define vb_connections (*(vb_connection **)&LOCAL(connections))
#define vb_connection_count LOCAL(connection_count)
#define vb_connection_size LOCAL(connection_size)
#define vb_serial LOCAL(serial)

/* what an object from outside calls for its events */
typedef struct {
    void **methods;
    vb_i4 references;
    vb_i4 type;
    vb_ptr owner;
    vb_i4 element;
    vb_i4 index;
} vb_sink;

static const vb_member *own_find_handler(vb_i4 t, vb_i4 event)
{
    const vb_class *c = CLASS(t);
    vb_i4 i;
    for (i = 0; i < c->method_count; i++) {
        if (c->methods[i].target == event) return &c->methods[i];
    }
    return 0;
}

static vb_i4 VB_CALL sink_query(vb_sink *self, vb_ptr id, vb_ptr *r)
{
    *r = 0;
    if (!own_same_id(id, id_unknown) && !own_same_id(id, id_dispatch) && (self->type == 0 || !own_same_id(id, CLASS(self->type)->interface_id))) return (vb_i4)0x80004002;
    self->references++;
    *r = (vb_ptr)self;
    return 0;
}

static vb_i4 VB_CALL sink_add_reference(vb_sink *self) { return ++self->references; }
static vb_i4 VB_CALL sink_release(vb_sink *self)
{
    vb_i4 n = --self->references;
    if (n == 0) FREE((vb_ptr)self);
    return n;
}
static vb_i4 VB_CALL sink_find_names(vb_sink *self, vb_ptr id, vb_ptr names, vb_i4 n, vb_i4 locale, vb_ptr r) { return (vb_i4)0x80004001; }
static vb_i4 VB_CALL sink_invoke(vb_sink *self, vb_i4 id, vb_ptr iid, vb_i4 locale, vb_i4 flags, vb_params *params, vb_ptr r, vb_exception *info, vb_i4 *bad)
{
    static const vb_call_name call = {M_METHOD, 0, 0, 0, 0, 0};
    const vb_member *m = self->type == 0 ? 0 : own_find_handler(self->type, id);
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr b = (vb_ptr)slots;
    vb_i4 i, n = params->count, e;
    /* as in VB6, for ADO an error means that the program does not agree */
    if (m == 0) return 0;
    if (n > MAX_ARGUMENTS) return (vb_i4)0x8002000E;
    I4(b) = 0;
    for (i = 1; i <= n; i++) {
        vb_ptr from = params->args + (n - i) * VB_VARIANT, to = b + i * VB_SLOT;
        if (VT(from) & 0x4000) MOVE(to, from)
        else own_load_var(to, from);
    }
    e = own_invoke_procedure(m->procedure, self->owner, &call, b, n, self->element ? (vb_ptr)&self->index : 0, 0);
    if (e != 0) own_end_program(e);
    for (i = 1; i <= n; i++) own_release_var(b + i * VB_SLOT);
    return 0;
}
#ifdef VB_PART
extern void *vb_sink_table[7];
#else
VB_SHARE void *vb_sink_table[7] = {(void *)sink_query, (void *)sink_add_reference, (void *)sink_release, (void *)object_info_count, (void *)object_info, (void *)sink_find_names, (void *)sink_invoke};
#endif

static vb_i4 own_advise(vb_connection *x)
{
    static const vb_i4 id[4] = {(vb_i4)0xB196B284, 0x101ABAB4, (vb_i4)0xAA009CB6, 0x071D3400};
    vb_ptr container = own_query(x->source, id);
    vb_sink *s;
    x->point = 0;
    if (container == 0) return 0;
    if (VB_METHOD(container, 4, (vb_ptr, vb_ptr, vb_ptr))(container, (vb_ptr)CLASS(x->type)->interface_id, (vb_ptr)&x->point) != 0) x->point = 0;
    own_release_reference(container);
    if (x->point == 0) return 0;
    s = (vb_sink *)NEW(sizeof(vb_sink));
    s->methods = vb_sink_table;
    s->references = 1;
    s->type = x->type;
    s->owner = x->owner;
    s->element = x->element;
    s->index = x->index;
    x->sink = (vb_ptr)s;
    if (VB_METHOD(x->point, 5, (vb_ptr, vb_ptr, vb_ptr))(x->point, x->sink, (vb_ptr)&x->cookie) == 0) return 1;
    own_release_reference(x->point);
    sink_release(s);
    return 0;
}

static vb_i4 own_connect(vb_i4 t, vb_ptr owner, vb_ptr variable, vb_ptr o, vb_i4 element, vb_i4 index)
{
    vb_connection x;
    vb_ptr other;
    own_zero((vb_ptr)&x, sizeof(x));
    x.type = t;
    x.source = o;
    x.owner = owner;
    x.variable = variable;
    x.element = element;
    x.index = index;
    if (CLASS(t)->interface_id != 0 && !own_advise(&x)) return VB_ERR_EVENTS;
    x.serial = ++vb_serial;
    if (vb_connection_count == vb_connection_size) {
        vb_connection *old = vb_connections;
        vb_connection_size = vb_connection_size * 2 + 16;
        vb_connections = (vb_connection *)NEW(vb_connection_size * sizeof(vb_connection));
        if (old != 0) {
            COPY_BYTES(vb_connections, old, vb_connection_count * sizeof(vb_connection));
            FREE((vb_ptr)old);
        }
    }
    vb_connections[vb_connection_count++] = x;
    if (CLASS(t)->interface_id == 0 && CLASS(t)->base != 0 && (other = own_library_object(o)) != 0) return own_connect(CLASS(t)->base, owner, variable, other, element, index);
    return 0;
}

static void own_disconnect_at(vb_i4 i)
{
    vb_connection x = vb_connections[i];
    vb_connection_count--;
    for (; i < vb_connection_count; i++) vb_connections[i] = vb_connections[i + 1];
    if (x.point != 0) {
        ((vb_sink *)x.sink)->type = 0;
        VB_METHOD(x.point, 6, (vb_ptr, vb_i4))(x.point, x.cookie);
        own_release_reference(x.point);
        sink_release((vb_sink *)x.sink);
    }
}

static void own_disconnect(vb_ptr variable)
{
    vb_i4 i;
    for (i = vb_connection_count - 1; i >= 0; i--) {
        if (vb_connections[i].variable == variable) own_disconnect_at(i);
    }
}

static void own_disconnect_elements(vb_ptr variable, vb_i4 first, vb_i4 last)
{
    vb_i4 i;
    for (i = vb_connection_count - 1; i >= 0; i--) {
        if (vb_connections[i].variable == variable && vb_connections[i].element && vb_connections[i].index >= first && vb_connections[i].index <= last) own_disconnect_at(i);
    }
}

/* in the slots are the object, the owner of the variable and the address of the variable */
static vb_i4 x_store_sink(vb_ptr a, vb_i4 t)
{
    vb_ptr o = P(a), owner = P(a + VB_SLOT), variable = P(a + 2 * VB_SLOT);
    vb_i4 e = 0;
    own_release(t, variable);
    if (o != 0) e = own_connect(t, owner, variable, o, 0, 0);
    if (e == 0) P(variable) = o;
    return e;
}

/* the same with an index at the end. The array can move later, so an element is known by the variable and its index */
static vb_i4 x_store_sink_element(vb_ptr a, vb_i4 t)
{
    vb_ptr o = P(a), variable = P(a + 2 * VB_SLOT), v = P(variable), old;
    vb_i4 index = I4(a + 3 * VB_SLOT);
    vb_u4 i;
    if (v == 0 || A_DIMS(v) != 1 || (i = (vb_u4)index - (vb_u4)A_FIRST(v, 0)) >= (vb_u4)A_COUNT(v, 0)) return VB_ERR_SUBSCRIPT;
    own_disconnect_elements(variable, index, index);
    if (o != 0) own_connect(t, P(a + VB_SLOT), variable, o, 1, index);
    old = P(A_DATA(v) + i * A_SIZE(v));
    P(A_DATA(v) + i * A_SIZE(v)) = o;
    own_release_reference(old);
    return 0;
}

/* the events of the object that VB_Base names are also those of the one that has it */
static vb_i4 own_is_base_of(vb_ptr o, vb_ptr base)
{
    while (o != 0) {
        o = own_base(o);
        if (o == base) return o != 0;
    }
    return 0;
}

/* an event is a procedure, whose parameters are at b, the object first. The handlers have the same parameters. As in VB6,
   the one who raises the event does not get their errors */
static vb_i4 x_next_event(vb_ptr b, vb_i4 event, const vb_param *params, vb_i4 count)
{
    vb_i4 limit = vb_serial, serial = 0, i, j, e, shift;
    SLOTS(slots, MAX_ARGUMENTS + 4);
    SLOTS(result, 1);
    vb_ptr top = (vb_ptr)slots;
    for (i = 0; i < vb_connection_count; i++) {
        vb_connection x = vb_connections[i];
        const vb_member *m;
        if (x.serial > limit) break;
        if (x.serial <= serial || (m = own_find_handler(x.type, event)) == 0) continue;
        if (CLASS(x.type)->interface_id != 0 || x.source != P(b) && !own_is_base_of(x.source, P(b))) continue;
        serial = x.serial;
        shift = (x.owner != 0) + (x.element != 0);
        if (m->procedure->count - shift != count - 1) return VB_ERR_ARGUMENTS;
        if (x.owner != 0) {
            P(top) = x.owner;
            own_add_reference(x.owner);
        }
        if (x.element) {
            if (m->procedure->params[shift - 1].flags & F_BYREF) P(top + (shift - 1) * VB_SLOT) = (vb_ptr)&x.index;
            else I4(top + (shift - 1) * VB_SLOT) = x.index;
        }
        for (j = 1; j < count; j++) MOVE(top + (shift + j - 1) * VB_SLOT, b + j * VB_SLOT)
        e = own_run(m->procedure, top, (vb_ptr)result);
        if (e != 0) own_end_program(e);
        own_release_reference(x.owner);
        if (m->procedure->result >= 0) own_release(own_slot(m->procedure->result), (vb_ptr)result);
        /* the list can be another one now */
        for (i = -1; i + 1 < vb_connection_count && vb_connections[i + 1].serial <= serial; i++) { }
    }
    return 0;
}

/* functions with addresses of arrays, for arrays of controls: the elements that are there */
static vb_i4 x_arraycountvar(vb_ptr a)
{
    vb_ptr v = P(P(a));
    vb_i4 i, n = 0, count = own_count(v);
    for (i = 0; i < count; i++) n += P(A_DATA(v) + i * A_SIZE(v)) != 0;
    I4(a) = n;
    return 0;
}

static vb_i4 x_arrayitemvar(vb_ptr a)
{
    vb_ptr v = P(P(a)), o = 0;
    vb_i4 i, count = own_count(v);
    for (i = 0; i < count && o == 0; i++) o = P(A_DATA(v) + i * A_SIZE(v));
    own_add_reference(o);
    P(a) = o;
    return 0;
}

/* 0 for an element that is not there */
static vb_i4 x_arrayelementvar(vb_ptr a)
{
    vb_ptr v = P(P(a)), o = 0;
    vb_i4 i = v == 0 ? -1 : I4(a + VB_SLOT) - A_FIRST(v, 0);
    if (i >= 0 && i < own_count(v)) o = P(A_DATA(v) + i * A_SIZE(v));
    own_add_reference(o);
    P(a) = o;
    return 0;
}

/* the bounds after Load or Unload of the element with this index */
static vb_i4 x_arrayfirstvar(vb_ptr a)
{
    vb_ptr v = P(P(a));
    vb_i4 index = I4(a + VB_SLOT);
    if (v == 0) return VB_ERR_SUBSCRIPT;
    I4(a) = index < A_FIRST(v, 0) ? index : A_FIRST(v, 0);
    return 0;
}

static vb_i4 x_arraylastvar(vb_ptr a)
{
    vb_ptr v = P(P(a));
    vb_i4 index = I4(a + VB_SLOT), last;
    if (v == 0) return VB_ERR_SUBSCRIPT;
    last = A_FIRST(v, 0) + A_COUNT(v, 0) - 1;
    if (index < 0) return 341;
    if (index >= A_FIRST(v, 0) && index <= last && P(A_DATA(v) + (index - A_FIRST(v, 0)) * A_SIZE(v)) != 0) return 360;
    I4(a) = index > last ? index : last;
    return 0;
}

static vb_i4 x_arraytrimvar(vb_ptr a)
{
    vb_ptr v = P(P(a));
    vb_i4 i, last;
    if (v == 0) return VB_ERR_SUBSCRIPT;
    last = A_FIRST(v, 0);
    for (i = 0; i < A_COUNT(v, 0); i++) {
        if (P(A_DATA(v) + i * A_SIZE(v)) != 0) last = A_FIRST(v, 0) + i;
    }
    I4(a) = last;
    return 0;
}

/* Array() with Option Base 1 */
static vb_i4 x_arrayfrom1var(vb_ptr a)
{
    if (P(a) != 0) A_FIRST(P(a), 0) = 1;
    return x_array(a);
}

static vb_i4 x_letbytes(vb_ptr a)
{
    COPY_BYTES(P(a), P(a + VB_SLOT), I4(a + 2 * VB_SLOT));
    return 0;
}

/* pairs of a condition and a value */
static vb_i4 x_switch(vb_ptr a)
{
    VB_ALIGN vb_i4 r[VB_VARIANT / 4], c[VB_VARIANT / 4];
    vb_ptr v = P(a);
    vb_i4 i, e, n = own_count(v);
    if (n & 1) return VB_ERR_CALL;
    r[0] = 1;
    r[1] = 0;
    for (i = 0; i < n; i += 2) {
        own_load_var((vb_ptr)c, A_DATA(v) + i * VB_VARIANT);
        if ((e = own_conv_var((vb_ptr)c, T_BOOL)) != 0) return e;
        if (c[0] != 0) {
            own_load_var((vb_ptr)r, A_DATA(v) + (i + 1) * VB_VARIANT);
            break;
        }
    }
    own_release_array(v);
    MOVE(a, (vb_ptr)r)
    return 0;
}

/* CallByName with the object, the name, the kind and an array of Variant */
static vb_i4 x_callbyname(vb_ptr a)
{
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr o = P(a), name = P(a + VB_SLOT), v = P(a + 3 * VB_SLOT), d, args = (vb_ptr)slots, names[1];
    VB_ALIGN vb_i4 r[VB_VARIANT / 4];
    vb_i4 i, e, id, n = own_count(v);
    if (o == 0) return VB_ERR_NOTHING;
    if (n > MAX_ARGUMENTS) return VB_ERR_ARGUMENTS;
    o = own_find_owner(o, name, VB_SIZE(name) >> 1, M_METHOD | M_GET | M_LET | M_SET);
    if ((d = own_query_members(o)) == 0) return VB_ERR_INTERFACE;
    names[0] = name;
    e = own_automation_error(own_find_names(d, names, 1, &id));
    if (e == 0) {
        for (i = 0; i < n; i++) own_load_var(args + (n - 1 - i) * VB_VARIANT, A_DATA(v) + i * VB_VARIANT);
        e = own_dispatch(d, I4(a + 2 * VB_SLOT), args, n, &id, 0, (vb_ptr)r);
        for (i = 0; i < n; i++) own_release_var(args + i * VB_VARIANT);
    }
    own_release_reference(d);
    if (e != 0) return e;
    own_release_reference(P(a));
    if (name != 0) f_SysFreeString(name);
    own_release_array(v);
    MOVE(a, (vb_ptr)r)
    return 0;
}

/* with the name of its project in front, as other programs know a class of a DLL, or without it. 0 if there is none */
static vb_i4 own_find_class(vb_ptr name, vb_i4 has_project)
{
    vb_i4 t;
    vb_ptr s;
    for (t = VB_FIRST_TYPE; t < VB_FIRST_TYPE + vb_type_count; t++) {
        if (CLASS(t) == 0 || CLASS(t)->kind != C_CLASS) continue;
        s = has_project ? CLASS(t)->prog_id : CLASS(t)->name;
        if (s != 0 && own_same_text(s, name)) return t;
    }
    return 0;
}

/* CLSIDFromProgID and CoCreateInstance for programs that use them with their own classes. These are found before those of
   other programs, as CreateObject does it */
static const vb_i4 id_mark[3] = {0x4A1C9E57, (vb_i4)0xD2036BA8, 0x7185F43E};
static vb_i4 own_leave_error(vb_i4 e);
static vb_i4 VB_CALL own_class_from_name(vb_ptr name, vb_ptr id)
{
    static vb_i4 (VB_CALL *f)(vb_ptr, vb_ptr);
    vb_i4 t, n = name == 0 ? 0 : own_length(name);
    for (t = VB_FIRST_TYPE; n > 0 && t < VB_FIRST_TYPE + vb_type_count; t++) {
        vb_ptr s = CLASS(t) == 0 || CLASS(t)->kind != C_CLASS ? 0 : CLASS(t)->prog_id;
        if (s == 0 || !own_same_characters(s, VB_SIZE(s) >> 1, name, n)) continue;
        I4(id) = t;
        COPY_BYTES(id + 4, id_mark, 12);
        return 0;
    }
    if (f == 0) f = (vb_i4 (VB_CALL *)(vb_ptr, vb_ptr))own_get("ole32", "CLSIDFromProgID");
    return f(name, id);
}

static vb_i4 VB_CALL own_create_by_id(vb_ptr id, vb_ptr outer, vb_i4 context, vb_ptr iid, vb_ptr *r)
{
    vb_handler c;
    vb_ptr o = 0;
    vb_i4 e;
    if (id == 0 || r == 0 || I4(id + 4) != id_mark[0] || I4(id + 8) != id_mark[1] || I4(id + 12) != id_mark[2]) return f_CoCreateInstance(id, outer, context, iid, (vb_ptr)r);
    *r = 0;
    if (outer != 0) return (vb_i4)0x80040110;
    VB_CATCH(c)
    if (own_enter(c.registers)) {
        VB_LEAVE(c)
        return own_leave_error(c.error);
    }
    e = own_create(I4(id), &o);
    VB_LEAVE(c)
    if (e != 0) return own_leave_error(e);
    e = object_query(o, iid, r);
    own_release_reference(o);
    return e;
}

#ifdef VB_THREADS
/* a method of a class, called with an object of another thread. The parameters are at the addresses, and the result goes to
   r as a procedure returns it */
static void own_call_far(vb_ptr o, vb_i4 type, vb_i4 member, const vb_ptr *a, vb_ptr r)
{
    const vb_member *m = &CLASS(type)->methods[member - 1];
    const vb_procedure *q = m->procedure;
    VB_ALIGN vb_i4 list[(MAX_ARGUMENTS + 1) * VB_VARIANT / 4], args[(MAX_ARGUMENTS + 1) * VB_VARIANT / 4], result[VB_VARIANT / 4];
    vb_i4 i, j, n = 0, e = 0;
    for (i = 1; i < q->count && e == 0; i++) {
        const vb_param *p = &q->params[i];
        vb_i4 is_direct = KIND(p->type) == K_OBJECT && CLASS(p->type)->is_direct;
        vb_i4 s = own_slot(p->type), count = p->flags & F_REST ? own_count(P(a[i - 1])) : 1;
        if (n + count > MAX_ARGUMENTS) e = VB_ERR_ARGUMENTS;
        else if (s == T_REC) e = VB_ERR_TYPE;
        for (j = 0; j < count && e == 0; j++, n++) {
            vb_ptr x = (vb_ptr)list + n * VB_VARIANT, v = p->flags & F_REST ? A_DATA(P(a[i - 1])) + j * VB_VARIANT : a[i - 1];
            CLEAR(x)
            if (p->flags & F_REST || (p->flags & F_BYREF && s == T_VAR)) {
                v = vb_target(v);
                if (VT(v) & 0x4000) {
                    MOVE(x, v)
                } else {
                    VT(x) = 0x400C;
                    P(x + 8) = v;
                }
            } else if (s == T_ARR) {
                VT(x) = (vb_u2)(0x6000 | own_kind(TYPE(p->type).element));
                P(x + 8) = v;
            } else if (p->flags & F_BYREF) {
                VT(x) = (vb_u2)(0x4000 | (is_direct ? 13 : own_kind(p->type)));
                P(x + 8) = v;
            } else if (s == T_VAR) {
                own_load_var(x, v);
            } else {
                VT(x) = (vb_u2)(is_direct ? 13 : own_kind(p->type));
                COPY_BYTES(x + 8, v, own_size(s));
            }
        }
    }
    for (i = 0; i < n; i++) MOVE((vb_ptr)args + i * VB_VARIANT, (vb_ptr)list + (n - 1 - i) * VB_VARIANT)
    result[0] = 0;
    if (e == 0) e = own_dispatch(o, m->kind, (vb_ptr)args, n, &member, 0, (vb_ptr)result);
    for (i = 0; i < n; i++) {
        vb_ptr x = (vb_ptr)args + (n - 1 - i) * VB_VARIANT, was = (vb_ptr)list + i * VB_VARIANT;
        const vb_param *p = &q->params[i + 1 < q->count ? i + 1 : q->count - 1];
        /* a text without an address has got one */
        if (VT(was) == 8 && P(was + 8) == 0 && P(x + 8) != 0) f_SysFreeString(P(x + 8));
        else if (!(p->flags & (F_BYREF | F_REST)) && own_slot(p->type) == T_VAR) own_release_var(x);
        else if ((VT(was) == 0x4009 || VT(was) == 0x400D) && KIND(p->type) == K_OBJECT && P(P(was + 8)) != 0 && e == 0) e = x_cast(P(was + 8), p->type);
    }
    if (e == 0 && q->result >= 0) {
        e = own_take_value((vb_ptr)result, q->result);
        if (e == 0) MOVE(r, (vb_ptr)result)
    } else {
        own_release_var((vb_ptr)result);
    }
    if (e != 0) own_raise(0, e);
}
#endif

/* an object of a class of the program by its name, for Forms.Add */
static vb_i4 x_createclassvar(vb_ptr a)
{
    vb_ptr name = P(a), o;
    vb_i4 e, t = own_find_class(name, 0);
    if (t == 0) t = own_find_class(name, 1);
    if (t == 0) return VB_ERR_CREATE;
    if ((e = own_create(t, &o)) != 0) return e;
    if (name != 0) f_SysFreeString(name);
    P(a) = o;
    return 0;
}

static vb_i4 x_hasclassvar(vb_ptr a)
{
    vb_ptr name = P(a);
    vb_i4 r = own_find_class(name, 1) != 0;
    if (name != 0) f_SysFreeString(name);
    P(a) = 0;
    I4(a) = -r;
    return 0;
}

/* fixed-length texts, from or to an address */
static vb_i4 x_load_fixed(vb_ptr a, vb_i4 t)
{
    P(a) = f_SysAllocStringByteLen(P(a), TYPE(t).size);
    return P(a) == 0 ? VB_ERR_SPACE : 0;
}

static vb_i4 x_store_fixed(vb_ptr a, vb_i4 t)
{
    vb_ptr s = P(a), to = P(a + VB_SLOT);
    vb_i4 n = VB_SIZE(s), i, size = TYPE(t).size;
    if (n > size) n = size;
    if (n > 0) COPY_BYTES(to, s, n);
    for (i = n; i < size; i += 2) VT(to + i) = 32;
    if (s != 0) f_SysFreeString(s);
    P(a) = 0;
    return 0;
}

/* comparisons of texts without regard to case */
static vb_i4 x_compare_text(vb_ptr a)
{
    vb_ptr x = P(a), y = P(a + VB_SLOT);
    vb_i4 n = VB_SIZE(x) >> 1, m = VB_SIZE(y) >> 1, r;
    if (n == 0 || m == 0) r = (n > m) - (n < m);
    else r = f_CompareStringW(VB_LOCALE, 0x30001, x, n, y, m) - 2;
    if (x != 0) f_SysFreeString(x);
    if (y != 0) f_SysFreeString(y);
    P(a + VB_SLOT) = 0;
    I4(a) = r;
    return 0;
}

/* one of the values had a type, which decides how they are compared. See CompareTyped in opcodes.txt for the mode */
static vb_i4 x_compare_typed(vb_ptr a, vb_i4 mode)
{
    static const vb_i4 masks[6] = {2, 5, 1, 3, 4, 6};
    vb_ptr b = a + VB_SLOT, typed = mode & 8 ? a : mode & 16 ? b : 0;
    vb_i4 h, i;
    if (!VB_VALUE(VT(a)) && (h = own_value(a)) != 0) return h;
    if (!VB_VALUE(VT(b)) && (h = own_value(b)) != 0) return h;
    if (VT(a) == 1 || VT(b) == 1) {
        h = 3;
    } else if (VT(a) == 8 && VT(b) == 8 || typed != 0 && VT(typed) == 8) {
        /* a String makes a text of the other value */
        SLOTS(slots, 2);
        vb_ptr r = (vb_ptr)slots;
        for (i = 0; i < 2; i++) {
            own_load_var(r + i * VB_SLOT, a + i * VB_SLOT);
            if ((h = own_conv_var(r + i * VB_SLOT, T_STR)) != 0) {
                if (i != 0) RELEASE_TEXT(r)
                return h;
            }
        }
        if (mode & 32) {
            if ((h = x_compare_text(r)) != 0) return h;
            h = I4(r);
        } else {
            h = vb_compare(P(r), P(r + VB_SLOT));
            RELEASE_TEXT(r)
            RELEASE_TEXT(r + VB_SLOT)
        }
        h = h < 0 ? 0 : h == 0 ? 1 : 2;
    } else {
        if (typed != 0) VT(typed) |= 0x8000;
        h = f_VarCmp(a, b, VB_LOCALE, mode & 32 ? 1 : 0);
        if (typed != 0) VT(typed) &= 0x7FFF;
        if (h < 0) return own_error(h);
    }
    own_release_var(a);
    own_release_var(b);
    if (h == 3) I4(a) = 1;
    else VAR_BOOL(a, -((masks[mode & 7] >> h) & 1))
    return 0;
}

static vb_i4 x_like_text(vb_ptr a)
{
    vb_i4 i;
    for (i = 0; i < 2; i++) {
        vb_ptr s = P(a + i * VB_SLOT);
        if (s != 0) {
            P(a + i * VB_SLOT) = own_fold(s);
            f_SysFreeString(s);
        }
    }
    return x_like(a);
}

/* calls of functions and methods from outside */
typedef struct {
    vb_ptr d[VB_VARIANT / VB_WORD];
} vb_variant;

/* a text as bytes, and back. An empty one without an address stays so */
static vb_ptr own_to_ansi(vb_ptr s)
{
    vb_i4 n, m = VB_SIZE(s) >> 1;
    vb_ptr r;
    if (s == 0) return 0;
    n = m == 0 ? 0 : f_WideCharToMultiByte(0, 0, s, m, 0, 0, 0, 0);
    r = f_SysAllocStringByteLen(0, n);
    if (n > 0) f_WideCharToMultiByte(0, 0, s, m, r, n, 0, 0);
    return r;
}

/* the variable gets the text, whose bytes are released */
static void own_from_ansi(vb_ptr variable, vb_ptr bytes)
{
    vb_i4 n, m = VB_SIZE(bytes);
    vb_ptr r = 0, old = P(variable);
    if (bytes != 0) {
        n = m == 0 ? 0 : f_MultiByteToWideChar(0, 0, bytes, m, 0, 0);
        r = f_SysAllocStringByteLen(0, n * 2);
        if (n > 0) f_MultiByteToWideChar(0, 0, bytes, m, r, n);
        f_SysFreeString(bytes);
    }
    P(variable) = r;
    if (old != 0) f_SysFreeString(old);
}

/* a method that is not called through IDispatch has failed. The object can have left a text for it. The name has the
   library, the interface and the method */
static vb_i4 own_take_status(vb_ptr o, const vb_i4 *id, vb_ptr name, vb_i4 h)
{
    static const vb_u2 parts[] = {'M', 'e', 't', 'h', 'o', 'd', ' ', 39, 39, ' ', 'o', 'f', ' ', 'o', 'b', 'j', 'e', 'c', 't', ' ', 39, 39, ' ', 'f', 'a', 'i', 'l', 'e', 'd'};
    vb_ptr s, info = 0, text = 0;
    vb_i4 e, i, first = 0, second = 0, end = VB_SIZE(name) >> 1, n;
    if (h >= 0) return 0;
    e = own_automation_error(h);
    if (id != 0 && (s = own_query(o, id_support)) != 0) {
        if (VB_METHOD(s, 3, (vb_ptr, vb_ptr))(s, (vb_ptr)id) == 0) f_GetErrorInfo(0, (vb_ptr)&info);
        own_release_reference(s);
    }
    own_clear_error();
    vb_err.number = e;
    if (e < 0 || e >= 1000) {
        for (i = 0; i < end; i++) {
            if (VT(name + i * 2) == ' ') end = i;
            else if (VT(name + i * 2) == '.') {
                second = first;
                first = i + 1;
            }
        }
        n = 29 + end - first + (first > 0 ? first - 1 - second : 0);
        vb_err.description = s = f_SysAllocStringByteLen(0, n * 2);
        COPY_BYTES(s, parts, 16);
        s += 16;
        COPY_BYTES(s, name + first * 2, (end - first) * 2);
        s += (end - first) * 2;
        COPY_BYTES(s, (vb_ptr)parts + 16, 26);
        s += 26;
        if (first > 0) {
            COPY_BYTES(s, name + second * 2, (first - 1 - second) * 2);
            s += (first - 1 - second) * 2;
        }
        COPY_BYTES(s, (vb_ptr)parts + 42, 16);
    }
    if (info != 0) {
        VB_METHOD(info, 5, (vb_ptr, vb_ptr))(info, (vb_ptr)&text);
        if (VB_SIZE(text) != 0) {
            MOVE_TEXT((vb_ptr)&vb_err.description, (vb_ptr)&text)
        } else if (text != 0) {
            f_SysFreeString(text);
        }
        VB_METHOD(info, 4, (vb_ptr, vb_ptr))(info, (vb_ptr)&vb_err.source);
        VB_METHOD(info, 6, (vb_ptr, vb_ptr))(info, (vb_ptr)&vb_err.help_file);
        VB_METHOD(info, 7, (vb_ptr, vb_ptr))(info, (vb_ptr)&vb_err.help_context);
        own_release_reference(info);
    }
    own_error_text((vb_ptr)&text);
    MOVE_TEXT((vb_ptr)&vb_err.description, (vb_ptr)&text)
    vb_err.raised = 1;
    return e;
}

/* the first call of a function, where Windows sees if the convention is wrong. The arguments have 8 bytes each, and the
   result comes after them */
static vb_i4 own_call_first(vb_ptr f, vb_i4 cdecl_call, const char *kinds, vb_i4 n, vb_i4 result_type, vb_i8 *w)
{
    vb_ptr pointers[MAX_ARGUMENTS];
    vb_u2 types[MAX_ARGUMENTS];
    VB_ALIGN vb_i4 x[MAX_ARGUMENTS][VB_VARIANT / 4], r[VB_VARIANT / 4];
    vb_i4 i, h;
    for (i = 0; i < n; i++) {
        char k = kinds[i];
        types[i] = k == 82 || k == 68 ? 5 : k == 67 ? 6 : k == 83 ? 4 : k == 78 ? 20 : 3;
        x[i][0] = types[i];
        *(vb_i8 *)&x[i][2] = w[i];
        pointers[i] = (vb_ptr)x[i];
    }
    r[0] = 0;
    f_SetLastError(0);
    h = f_DispCallFunc(0, f, cdecl_call ? 1 : 4, result_type, n, (vb_ptr)types, (vb_ptr)pointers, (vb_ptr)r);
    vb_dll_error = f_GetLastError();
    w[n] = *(vb_i8 *)&r[2];
    return own_automation_error(h);
}

/* a function with any number of arguments. The fixed ones are in the slots from b on, the others in an array of
   Variant. The kinds are described in mdNative */
static vb_i4 own_call_rest(vb_ptr f, vb_i4 cdecl_call, const char *kinds, vb_i4 ansi, vb_ptr b, vb_i4 result_type, vb_ptr r)
{
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr top = (vb_ptr)slots, v, pointers[MAX_ARGUMENTS], texts[MAX_ARGUMENTS];
    vb_u2 types[MAX_ARGUMENTS];
    VB_ALIGN vb_i4 x[VB_VARIANT / 4];
    vb_i4 i, n = 0, h, count;
    for (; kinds[n] != 80; n++) {
        vb_ptr a = top + n * VB_VARIANT;
        char k = kinds[n];
        types[n] = k == 82 || k == 68 ? 5 : k == 67 ? 6 : k == 83 ? 4 : k == 78 ? 20 : VB_WORD == 8 && k != 76 && k != 79 && k != 73 && k != 66 ? 20 : 3;
        I4(a) = types[n];
        I8(a + 8) = I8(b + n * VB_SLOT);
        texts[n] = 0;
        if (k == 84) {
            P(a + 8) = P(P(b + n * VB_SLOT));
            if (ansi) P(a + 8) = texts[n] = own_to_ansi(P(a + 8));
        }
        pointers[n] = a;
    }
    v = P(P(b + n * VB_SLOT));
    count = own_count(v);
    if (n + count > MAX_ARGUMENTS) return VB_ERR_ARGUMENTS;
    for (i = 0; i < count; i++, n++) {
        vb_ptr a = top + n * VB_VARIANT;
        own_load_var(a, A_DATA(v) + i * VB_VARIANT);
        pointers[n] = a;
        switch (VT(a)) {
        case 4:
            VAR_R8(a, R4(a + 8))
            break;
        case 2: case 11:
            VAR_I4(a, I2(a + 8))
            break;
        case 17:
            VAR_I4(a, U1(a + 8))
            break;
        case 7:
            VT(a) = 5;
            break;
        case 8:
            if (ansi) {
                vb_ptr s = P(a + 8);
                P(a + 8) = own_to_ansi(s);
                if (s != 0) f_SysFreeString(s);
            }
            break;
        }
        types[n] = VT(a) == 8 || VT(a) == 9 ? (VB_WORD == 8 ? 20 : 3) : VT(a);
    }
    x[0] = 0;
    h = f_DispCallFunc(0, f, cdecl_call ? 1 : 4, result_type == 0 ? 0 : result_type, n, (vb_ptr)types, (vb_ptr)pointers, (vb_ptr)x);
    vb_dll_error = f_GetLastError();
    for (i = 0; i < n - count; i++) {
        if (texts[i] != 0) own_from_ansi(P(b + i * VB_SLOT), texts[i]);
    }
    for (i = n - count; i < n; i++) {
        if (VT(pointers[i]) >= 8) own_release_var(pointers[i]);
    }
    if (h != 0) return own_automation_error(h);
    if (result_type != 0) I8(r) = I8(x + 2);
    return 0;
}

/* interfaces from type libraries that a class implements. The object answers for all others, so that IUnknown is the
   same for all of them */

/* leaves the text of an error for programs that ask for it. The result is an HRESULT */
static vb_i4 own_leave_error(vb_i4 e)
{
    vb_ptr x = 0, info, text = 0;
    own_set_error(e);
    own_error_text((vb_ptr)&text);
    if (f_CreateErrorInfo((vb_ptr)&x) == 0) {
        static const vb_i4 id[4] = {0x1CF2B120, 0x101B547D, 0x0008658E, 0x19D12B2B};
        VB_METHOD(x, 4, (vb_ptr, vb_ptr))(x, vb_err.source);
        VB_METHOD(x, 5, (vb_ptr, vb_ptr))(x, text);
        VB_METHOD(x, 6, (vb_ptr, vb_ptr))(x, vb_err.help_file);
        VB_METHOD(x, 7, (vb_ptr, vb_i4))(x, vb_err.help_context);
        if ((info = own_query(x, id)) != 0) {
            f_SetErrorInfo(0, info);
            own_release_reference(info);
        }
        own_release_reference(x);
    }
    if (text != 0) f_SysFreeString(text);
    vb_fault = 0;
    vb_err.raised = 0;
    return e > 0 && e <= VB_MAX_ERROR ? (vb_i4)(0x800A0000u | e) : e;
}

static vb_i4 VB_CALL support_query(vb_ptr self, vb_ptr id, vb_ptr *r);
static vb_i4 VB_CALL support_keep(vb_ptr self) { return 1; }
static vb_i4 VB_CALL support_ask(vb_ptr self, vb_ptr id) { return 0; }
static void *const vb_support_table[4] = {(void *)support_query, (void *)support_keep, (void *)support_keep, (void *)support_ask};
#ifdef VB_PART
extern void *const *vb_support;
#else
VB_SHARE void *const *vb_support = vb_support_table;
#endif
static vb_ptr own_get_support(void) { return (vb_ptr)&vb_support; }
static vb_i4 VB_CALL support_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    *r = own_same_id(id, id_support) || own_same_id(id, id_unknown) ? self : 0;
    return *r != 0 ? 0 : (vb_i4)0x80004002;
}

#ifndef VB_PART
VB_CODE vb_i4 VB_CALL view_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    *r = 0;
    if (own_same_id(id, id_support)) {
        *r = (vb_ptr)&vb_support;
        return 0;
    }
    if (own_same_id((vb_ptr)CLASS(((vb_view *)self)->type)->interface_id, id_container) && !own_same_id(id, id_container)) {
        /* the form, which is a class of the program without this interface */
        vb_ptr o = own_library_object(((vb_view *)self)->object);
        if (o != 0) return VB_METHOD(o, 0, (vb_ptr, vb_ptr, vb_ptr))(o, id, (vb_ptr)r);
    }
    if (own_same_id(id, CLASS(((vb_view *)self)->type)->interface_id)) {
        own_add_reference(((vb_view *)self)->object);
        *r = self;
        return 0;
    }
    return object_query(own_outer(((vb_view *)self)->object), id, r);
}
#endif

static vb_i4 VB_CALL view_add_reference(vb_ptr self) { return object_add_reference(((vb_view *)self)->object); }
static vb_i4 VB_CALL view_release(vb_ptr self) { return object_release(((vb_view *)self)->object); }

/* a member of an interface by its name, 0 if there is none */
static vb_i4 own_find_interface_method(const vb_class *c, vb_ptr name, vb_i4 length, vb_i4 kinds)
{
    vb_i4 i;
    for (i = 1; i <= c->method_count; i++) {
        const vb_member *m = &c->methods[i - 1];
        if ((m->kind & kinds) == 0) continue;
        if (length == 0 ? m->target == 0 : own_same_characters(m->name, VB_SIZE(m->name) >> 1, name, length)) return i;
    }
    return 0;
}

static vb_i4 own_find_part(vb_ptr names, vb_ptr name, vb_i4 length)
{
    vb_i4 i, n = VB_SIZE(names) >> 1, first = 0, k = 0;
    for (i = 0; i <= n; i++) {
        if (i < n && VT(names + i * 2) != ',') continue;
        if (own_same_characters(names + first * 2, i - first, name, length)) return k;
        first = i + 1;
        k++;
    }
    return -1;
}

static vb_i4 VB_CALL view_find_names(vb_ptr self, vb_ptr id, vb_ptr *names, vb_i4 n, vb_i4 locale, vb_i4 *r)
{
    const vb_class *c = CLASS(((vb_view *)self)->type);
    vb_i4 i, k;
    for (i = 0; i < n; i++) r[i] = -1;
    if (n < 1 || (k = own_find_interface_method(c, names[0], own_length(names[0]), M_METHOD | M_GET | M_LET | M_SET)) == 0) return (vb_i4)0x80020006;
    r[0] = c->methods[k - 1].target;
    for (i = 1; i < n; i++) {
        r[i] = own_find_part(c->methods[k - 1].params, names[i], own_length(names[i]));
        if (r[i] < 0) return (vb_i4)0x80020006;
    }
    return 0;
}

/* the method of the class for one of the interface */
static const vb_member *own_find_link(vb_i4 t, vb_i4 type, const vb_member *m)
{
    const vb_class *c = CLASS(t);
    vb_i4 i, n, k = VB_SIZE(m->name) >> 1;
    vb_ptr part = own_short_name(CLASS(type)->name, &n);
    for (i = 0; i < c->method_count; i++) {
        const vb_member *x = &c->methods[i];
        if (x->kind != m->kind || VB_SIZE(x->name) >> 1 != n + 1 + k || VT(x->name + n * 2) != '_') continue;
        if (own_same_characters(x->name, n, part, n) && own_same_characters(x->name + n * 2 + 2, k, m->name, k)) return x;
    }
    return 0;
}

static vb_i4 VB_CALL view_invoke(vb_ptr self, vb_i4 id, vb_ptr iid, vb_i4 locale, vb_i4 flags, vb_params *params, vb_ptr r, vb_exception *info, vb_i4 *bad)
{
    vb_view *v = (vb_view *)self;
    const vb_class *c = CLASS(v->type);
    const vb_member *m = 0;
    SLOTS(slots, MAX_ARGUMENTS + 1);
    vb_ptr b = (vb_ptr)slots, named[MAX_ARGUMENTS];
    vb_call_name call;
    vb_i4 i, n = params->count, e, place = PLACE_UNKNOWN;
    flags &= 0xFFFF;
    if (flags & M_METHOD) flags |= M_GET;
    for (i = 0; i < c->method_count && m == 0; i++) {
        if (c->methods[i].target == id && c->methods[i].kind & flags) m = &c->methods[i];
    }
    if (m == 0 || (m = own_find_link(O_TYPE(v->object), v->type, m)) == 0 || m->procedure == 0) return (vb_i4)0x80020003;
    if (n > MAX_ARGUMENTS) return (vb_i4)0x8002000E;
    own_zero((vb_ptr)&call, sizeof(call));
    call.kind = flags;
    call.count = n;
    call.place = &place;
    if (r != 0) I4(r) = 0;
    if (!(flags & (M_LET | M_SET))) {
        call.named_count = params->named_count;
        call.named = named;
        for (i = 0; i < call.named_count; i++) {
            vb_i4 k = I4(params->named + i * 4) + 1;
            named[call.named_count - 1 - i] = k > 0 && k < m->procedure->count ? m->procedure->params[k].name : 0;
        }
    }
    I4(b) = 0;
    for (i = 1; i <= n; i++) {
        vb_ptr from = params->args + (n - i) * VB_VARIANT, to = b + i * VB_SLOT;
        if (VT(from) & 0x4000) MOVE(to, from)
        else own_load_var(to, from);
    }
    e = own_invoke_procedure(m->procedure, v->object, &call, b, n, 0, r);
    for (i = 1; i <= n; i++) own_release_var(b + i * VB_SLOT);
    return e == 0 ? 0 : own_give_status(e, place, info, bad);
}

/* the view of an object for the interface with this id, without a new reference. 0 if its class does not implement it */
static vb_ptr own_view(vb_ptr o, vb_ptr id)
{
    const vb_class *c = CLASS(O_TYPE(o));
    vb_view *v;
    vb_i4 i;
    for (i = 0; i < c->interface_count; i++) {
        vb_i4 t = c->interfaces[i];
        const vb_table *x;
        if (CLASS(t)->interface_id == 0 || !own_same_id(id, CLASS(t)->interface_id)) continue;
        for (v = (vb_view *)O_VIEWS(o); v != 0; v = v->next) {
            if (v->type == t) return (vb_ptr)v;
        }
        for (x = vb_tables; x->class_type != 0; x++) {
            if (x->class_type != O_TYPE(o) || x->type != t) continue;
            v = (vb_view *)NEW(sizeof(vb_view));
            v->methods = (vb_ptr)x->methods;
            v->object = o;
            v->type = t;
            v->next = (vb_view *)O_VIEWS(o);
            O_VIEWS(o) = (vb_ptr)v;
            return (vb_ptr)v;
        }
    }
    return 0;
}

#ifdef VB_TABLES
/* what the address of an object is for a variable of a class that it implements, without a new reference */
static vb_ptr own_class_view(vb_ptr o, vb_i4 t)
{
    vb_view *v;
    const vb_table *x;
    if (!own_is_own(o) || O_TYPE(o) == t) return o;
    for (v = (vb_view *)O_VIEWS(o); v != 0; v = v->next) {
        if (v->type == t) return (vb_ptr)v;
    }
    for (x = vb_tables; x->class_type != 0; x++) {
        if (x->class_type != O_TYPE(o) || x->type != t) continue;
        v = (vb_view *)NEW(sizeof(vb_view));
        v->methods = (vb_ptr)x->methods;
        v->object = o;
        v->type = t;
        v->next = (vb_view *)O_VIEWS(o);
        O_VIEWS(o) = (vb_ptr)v;
        return (vb_ptr)v;
    }
    return o;
}

static vb_i4 x_classviewvar(vb_ptr a)
{
    vb_ptr o = P(a), v = own_class_view(o, I4(a + VB_SLOT));
    own_add_reference(v);
    own_release_reference(o);
    P(a) = v;
    return 0;
}

/* the methods of a class at the places of VB6, which machine code of a program looks for. It recognizes them by the first byte, 81
   for a variable and E9, which is the second one here, for a method: sub ecx, 0 or jmp to the next instruction / mov eax, function /
   jmp eax. The linker puts the section into the code */
#pragma pack(push, 1)
typedef struct {
    vb_u1 start[7];
    void *function;
    vb_u1 end[2];
} vb_jump;
#pragma pack(pop)
#if defined(_MSC_VER) && !defined(__clang__)
#pragma section(".vbjump", read, execute)
#define VB_JUMP __declspec(allocate(".vbjump"))
#else
#define VB_JUMP __attribute__((section(".vbjump")))
#endif
#define JUMP(x) { {0x81, 0xE9, 0, 0, 0, 0, 0xB8}, (void *)(x), {0xFF, 0xE0} }
#endif

/* calls of the program on other threads are refused and counted */
#define VB_ERR_THREAD 51
VB_SHARE volatile vb_i4 vb_refused;
static vb_i4 own_is_other_thread(void)
{
#ifdef VB_APARTMENT
    /* each thread that has created objects has an apartment */
    if (own_get_local() != 0) return 0;
#ifdef VB_THREADS
    own_open_thread(1);
    return 0;
#endif
#else
    if (f_GetCurrentThreadId() == vb_thread) return 0;
#endif
    vb_refused++;
    return 1;
}

#if defined(VB_THREADS) && !defined(VB_PART)
/* the memory of a thread is released with it, but as in VB6 not the objects in its module variables. Before Vista there is
   nothing that tells the program about the end of a thread */
static vb_i4 vb_end_index;
static vb_i4 (VB_CALL *vb_set_end)(vb_i4, vb_ptr);
static void VB_CALL own_close_thread(vb_ptr memory)
{
    if (memory == 0) return;
    if (own_get_local() == memory) TlsSetValue(vb_tls, 0);
    FREE(memory);
}

/* the first thread runs the Main of all projects itself */
static void own_add_thread(vb_i4 size, vb_i4 other)
{
    vb_ptr memory;
    vb_i4 i;
    if (!other) {
        vb_i4 (VB_CALL *f)(void (VB_CALL *)(vb_ptr)) = (vb_i4 (VB_CALL *)(void (VB_CALL *)(vb_ptr)))own_get("kernel32", "FlsAlloc");
        vb_tls = TlsAlloc();
        if (f != 0 && (vb_end_index = f(own_close_thread)) != -1) vb_set_end = (vb_i4 (VB_CALL *)(vb_i4, vb_ptr))own_get("kernel32", "FlsSetValue");
    }
    memory = NEW(VB_LOCAL_HEAD + size);
    TlsSetValue(vb_tls, memory);
    own_start_thread();
    if (other) {
        if (vb_set_end != 0) vb_set_end(vb_end_index, memory);
    } else {
        for (i = 0; i < 8; i++) LOCAL(projects)[i] = -1;
    }
}
#endif

/* while the program shows the error that ends it, no code of it runs any more. Its windows still draw themselves */
VB_SHARE vb_i4 vb_failed;
static vb_ptr own_ignore_message(vb_ptr window, vb_i4 message, vb_ptr w, vb_ptr l)
{
    vb_i4 (VB_CALL *test)(vb_ptr) = (vb_i4 (VB_CALL *)(vb_ptr))own_get("user32", "IsWindow");
    vb_ptr (VB_CALL *run)(vb_ptr, vb_i4, vb_ptr, vb_ptr) = (vb_ptr (VB_CALL *)(vb_ptr, vb_i4, vb_ptr, vb_ptr))own_get("user32", "DefWindowProcW");
    return test(window) ? run(window, message, w, l) : 0;
}

#ifdef VB_LEAKS
/* for test\check-leaks.ps1. A program that releases everything leaves the same number of blocks after each run. Windows
   sometimes takes memory for itself once, a leak is there in each series */
static vb_i4 own_list_blocks(vb_ptr *list, vb_i4 size)
{
    vb_i4 (VB_CALL *find)(vb_i4, vb_ptr) = (vb_i4 (VB_CALL *)(vb_i4, vb_ptr))own_get("kernel32", "GetProcessHeaps");
    vb_i4 (VB_CALL *walk)(vb_ptr, vb_ptr) = (vb_i4 (VB_CALL *)(vb_ptr, vb_ptr))own_get("kernel32", "HeapWalk");
    vb_ptr heaps[64], entry[8];
    vb_i4 i, n = 0, count = find(64, (vb_ptr)heaps);
    for (i = 0; i < count && i < 64; i++) {
        entry[0] = 0;
        while (walk(heaps[i], (vb_ptr)entry)) {
            if (!(VT((vb_ptr)entry + VB_WORD + 6) & 4)) continue;
            if (n < size) list[n] = entry[0];
            n++;
        }
    }
    return n;
}

/* the start of each block that one run leaves, as text */
static void own_show_leaks(vb_i4 (*run)(void))
{
    vb_i4 (VB_CALL *write)(vb_ptr, const char *, vb_i4, vb_ptr, vb_ptr) = (vb_i4 (VB_CALL *)(vb_ptr, const char *, vb_i4, vb_ptr, vb_ptr))own_get("kernel32", "WriteFile");
    vb_ptr out = ((vb_ptr (VB_CALL *)(vb_i4))own_get("kernel32", "GetStdHandle"))(-12), *before = (vb_ptr *)NEW(0x100000), *after = (vb_ptr *)NEW(0x100000);
    vb_i4 i, j, k, size = 0x100000 / VB_WORD, n, m;
    char s[66];
    n = own_list_blocks(before, size);
    run();
    m = own_list_blocks(after, size);
    for (i = 0; i < m && i < size; i++) {
        for (j = 0; j < n && j < size && before[j] != after[i]; j++) { }
        if (j < n && j < size) continue;
        for (k = 0; k < 64; k++) s[k] = U1(after[i] + k) >= 32 && U1(after[i] + k) < 127 ? (char)U1(after[i] + k) : (char)46;
        s[64] = 10;
        write(out, s, 65, (vb_ptr)&k, 0);
    }
}

/* the library keeps some windows for itself */
static vb_i4 VB_CALL own_close_window(vb_ptr window, vb_ptr unused)
{
    ((vb_i4 (VB_CALL *)(vb_ptr))own_get("user32", "DestroyWindow"))(window);
    return 1;
}

static vb_i4 own_find_leaks(vb_i4 (*run)(void))
{
    vb_i4 series, i, before = 0, after = 0;
    ((vb_i4 (VB_CALL *)(vb_i4))own_get("imm32", "ImmDisableIME"))(-1);
    for (series = 0; series < 9; series++) {
        before = after;
        for (i = 0; i < 20; i++) {
            run();
            ((vb_i4 (VB_CALL *)(vb_i4, vb_ptr, vb_ptr))own_get("user32", "EnumThreadWindows"))(vb_thread, (vb_ptr)own_close_window, 0);
        }
        after = own_list_blocks(0, 0);
        if (series > 0 && after - before < 20) return 0;
    }
    own_show_leaks(run);
    return 1000 + (after - before) / 20;
}
#endif

#ifdef VB_LIBRARY
/* a DLL. The compiler makes a function for each method and each public variable of the classes that others can use */
VB_SHARE const vb_shared *const *vb_library_classes;
VB_SHARE const vb_ptr *vb_library_texts;
VB_SHARE vb_i4 vb_library_count;

/* for mdOwnLibrary.bas: the texts of a class, or those of the library for class 0 */
static vb_i4 vb_library_size(void) { return vb_library_count; }
static vb_i4 vb_library_text(vb_i4 class_index, vb_i4 part, vb_ptr variable)
{
    const vb_shared *s = class_index == 0 ? 0 : vb_library_classes[class_index - 1];
    vb_ptr text = s == 0 ? vb_library_texts[part] : part == 0 || part == 3 && s->creatable ? s->name : part == 1 ? s->class_text : part == 2 ? s->interface_text : 0;
    vb_store_text(variable, text);
    return 0;
}

/* an object from outside can stand for one of the type */
static vb_i4 own_fits(vb_ptr o, vb_i4 t)
{
    return o == 0 || own_is_kind(o, t);
}

#endif

#if defined(VB_LIBRARY) || defined(VB_TABLES)
/* the type library says IDispatch for objects of other libraries. Only an enumerator does not have it */
static void own_give_object(vb_ptr variable)
{
    vb_ptr o = P(variable), d = own_query(o, id_dispatch);
    if (d == 0) return;
    P(variable) = d;
    own_release_reference(o);
}

#ifdef VB_LIBRARY
/* the variable of the caller gets the object back in the same way */
static void own_return_object(vb_ptr variable, vb_ptr holder)
{
    if (variable != 0) {
        vb_ptr old = P(variable);
        P(variable) = P(holder);
        own_give_object(variable);
        own_release_reference(old);
    } else {
        own_release_reference(P(holder));
    }
    P(holder) = 0;
}
#else
#define own_is_wrong_thread(o) 0
#define VB_WRONG_THREAD 0
#endif

static vb_i4 own_get_field(vb_ptr o, vb_i4 f, vb_ptr r)
{
    const vb_class *c = CLASS(O_TYPE(o));
    vb_i4 t = c->fields[f - 1].type;
    vb_ptr a = FIELD(o, c, f);
    if (r == 0) return (vb_i4)0x80004003;
    if (own_slot(t) == T_ARR) P(r) = own_copy_array(P(a));
    else if (own_slot(t) == T_VAR) own_load_var(r, a);
    else own_copy(own_slot(t), a, r);
    if (KIND(t) == K_OBJECT && CLASS(t)->kind == C_EXTERNAL) own_give_object(r);
    return 0;
}

/* the value stays with the caller */
static vb_i4 own_put_field(vb_ptr o, vb_i4 f, vb_i4 kind, vb_i4 type, vb_ptr value)
{
    SLOTS(slots, 2);
    vb_ptr b = (vb_ptr)slots;
    vb_call_name call;
    vb_i4 e;
    VB_ALIGN vb_i4 v[VB_VARIANT / 4];
    own_zero((vb_ptr)&call, sizeof(call));
    call.kind = kind;
    call.count = 1;
    call.name = CLASS(O_TYPE(o))->fields[f - 1].name;
    if (type != 12) {
        v[0] = type;
        v[1] = 0;
        P(v + 2) = value;
        value = (vb_ptr)v;
    }
    I4(b) = 9;
    I4(b + 4) = 0;
    P(b + 8) = o;
    own_add_reference(o);
    own_load_var(b + VB_SLOT, value);
    e = own_call_member(2, &call, o, b);
    if (e != 0) {
        own_release_var(b + VB_SLOT);
        own_release_var(b);
    }
    return e == 0 ? 0 : own_leave_error(e);
}

#endif

#ifdef VB_LIBRARY
static vb_i4 VB_CALL shared_info_count(vb_ptr self, vb_i4 *r)
{
    *r = 1;
    return 0;
}

/* the description is in the resources of the DLL */
static vb_i4 VB_CALL shared_info(vb_ptr self, vb_i4 n, vb_i4 locale, vb_ptr *r)
{
    static volatile vb_ptr types;
    vb_ptr loaded = 0;
    if (r == 0) return (vb_i4)0x80004003;
    *r = 0;
    if (types == 0) {
        vb_ptr name = NEW(0x10000);
        f_GetModuleFileNameW(vb_instance(), name, 0x7FFF);
        n = f_LoadTypeLibEx(name, 2, (vb_ptr)&loaded);
        FREE(name);
        if (n != 0) return n;
        types = loaded;
    }
    return VB_METHOD(types, 6, (vb_ptr, vb_ptr, vb_ptr))(types, (vb_ptr)CLASS(O_TYPE(self))->shared->interface_id, (vb_ptr)r);
}

/* an object is only for the thread that has created it. COM calls it there */
#define VB_WRONG_THREAD (vb_i4)0x8001010E
static vb_i4 own_is_wrong_thread(vb_ptr self)
{
    return O_THREAD(own_unview(self)) != f_GetCurrentThreadId();
}

/* runs Main for the first object of the DLL, or of the apartment. False if it has failed */
VB_CODE vb_i4 own_is_ready(void);

/* class factories live as long as the DLL */
typedef struct {
    void *const *methods;
    const vb_shared *shared;
} vb_factory;

static vb_i4 VB_CALL factory_query(vb_ptr self, vb_ptr id, vb_ptr *r)
{
    static const vb_i4 id_factory[4] = {1, 0, 0xC0, 0x46000000};
    *r = own_same_id(id, id_unknown) || own_same_id(id, id_factory) ? self : 0;
    return *r != 0 ? 0 : (vb_i4)0x80004002;
}
static vb_i4 VB_CALL factory_keep(vb_ptr self) { return 1; }
static vb_i4 VB_CALL factory_lock(vb_ptr self, vb_i4 lock) { return 0; }
static vb_i4 VB_CALL factory_create(vb_ptr self, vb_ptr outer, vb_ptr id, vb_ptr *r)
{
    vb_handler c;
    vb_ptr o;
    vb_i4 e;
    *r = 0;
    if (outer != 0) return (vb_i4)0x80040110;
#ifndef VB_APARTMENT
    if (own_is_other_thread()) return VB_WRONG_THREAD;
#endif
    if (!own_is_ready()) return (vb_i4)0x8000FFFF;
    VB_CATCH(c)
    if (own_enter(c.registers)) {
        VB_LEAVE(c)
        return own_leave_error(c.error);
    }
    e = own_create(((vb_factory *)self)->shared->type, &o);
    VB_LEAVE(c)
    if (e != 0) return own_leave_error(e);
    e = object_query(o, id, r);
    own_release_reference(o);
    return e;
}
static void *const vb_factory_table[5] = {(void *)factory_query, (void *)factory_keep, (void *)factory_keep, (void *)factory_create, (void *)factory_lock};

/* other threads see the list only when it is filled, volatile keeps this order. Two threads can make one at the same time,
   and both lists stay */
static vb_i4 own_get_factory(vb_ptr id, vb_ptr iid, vb_ptr *r)
{
    static vb_factory *volatile list;
    vb_factory *factories = list;
    vb_i4 i;
    if (factories == 0) {
        volatile vb_factory *made = (vb_factory *)NEW(vb_library_count * sizeof(vb_factory));
        for (i = 0; i < vb_library_count; i++) {
            made[i].methods = vb_factory_table;
            made[i].shared = vb_library_classes[i];
        }
        factories = (vb_factory *)made;
        list = factories;
    }
    for (i = 0; i < vb_library_count; i++) {
        if (factories[i].shared->creatable && own_same_id(id, factories[i].shared->class_id)) return factory_query((vb_ptr)&factories[i], iid, r);
    }
    return (vb_i4)0x80040111;
}
#endif
