/* The only function of veb-tcc-x86.dll: C code to an object file, with the source of TCC as it is. It is stdcall because
   VB6 cannot call the cdecl functions of libtcc. The definitions of TCC are inside, so it needs no other files */

#define ONE_SOURCE 1
#include "tcc.h"

/* TCC gets the name of the object file in UTF-8, but the functions of the C library expect the code page of Windows */
static int veb_open(const char *name, int flags, ...)
{
    WCHAR wide[MAX_PATH * 2];

    if (!MultiByteToWideChar(CP_UTF8, 0, name, -1, wide, MAX_PATH * 2))
        return -1;
    return _wopen(wide, flags, 0600);
}

/* an old object file is replaced when the new one is opened */
static int veb_unlink(const char *name)
{
    return 0;
}

#undef open
#undef unlink
#define open veb_open
#define unlink veb_unlink

#include "libtcc.c"

typedef struct {
    char *text;
    int size;
    int used;
} veb_messages;

static void veb_add_message(void *opaque, const char *message)
{
    veb_messages *to = opaque;
    int length = strlen(message);

    if (to->used + length + 3 > to->size)
        return;
    memcpy(to->text + to->used, message, length);
    memcpy(to->text + to->used + length, "\r\n", 3);
    to->used += length + 2;
}

/* code ends with a zero. The result is 0 when the object file was written, otherwise text has the errors */
__declspec(dllexport) int __stdcall veb_tcc_compile(const char *code, const WCHAR *object, char *text, int size)
{
    veb_messages messages = { text, size, 0 };
    char name[MAX_PATH * 3];
    TCCState *state;
    int result = -1;

    if (size > 0)
        text[0] = 0;
    if (!WideCharToMultiByte(CP_UTF8, 0, object, -1, name, sizeof(name), NULL, NULL))
        return result;
    state = tcc_new();
    if (!state)
        return result;
    tcc_set_error_func(state, &messages, veb_add_message);
    if (tcc_set_options(state, "-w -nostdinc -nostdlib") >= 0 && tcc_set_output_type(state, TCC_OUTPUT_OBJ) >= 0
            && tcc_compile_string(state, code) >= 0)
        result = tcc_output_file(state, name);
    tcc_delete(state);
    return result;
}