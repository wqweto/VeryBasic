/* Threads that use a class of counter.veb through COM. check-threads.ps1 compiles this with the compiler that comes with veb,
   which has no headers */
#ifdef _WIN64
typedef long long word;
#define CALL
#else
typedef int word;
#define CALL __attribute__((stdcall))
#endif
typedef unsigned short text;
typedef struct { short vt; short r[3]; union { int i; double d; word p; } v; word more; } variant;
typedef struct { variant *args; int *named; int count, named_count; } params;

word CALL CreateThread(void *security, word stack, void *start, void *parameter, int flags, int *id);
int CALL GetCurrentThreadId(void);
int CALL WaitForMultipleObjects(int count, word *handles, int all, int time);
int CALL MsgWaitForMultipleObjects(int count, word *handles, int all, int time, int mask);
int CALL PeekMessageW(void *message, word window, int first, int last, int remove);
word CALL DispatchMessageW(void *message);
word CALL CreateEventW(void *security, int manual, int state, void *name);
int CALL SetEvent(word event);
int CALL CloseHandle(word handle);
int CALL CoInitializeEx(void *reserved, int model);
void CALL CoUninitialize(void);
int CALL CoCreateInstance(void *id, void *outer, int context, void *interface_id, void *object);

static const int id_dispatch[4] = {0x20400, 0, 0xC0, 0x46000000}, none[4];
static int id[4];
/* a thread waits here until all have their objects */
static word ready[8], go;

typedef struct { int model, number; int error, own_thread, mains, count, kept, work; } job;

static int call(word object, text *name, int value)
{
    word *methods = *(word **)object;
    int member, h;
    variant a = {0}, r = {0};
    params p = {0};
    a.vt = 3;
    a.v.i = value;
    p.args = &a;
    p.count = value != 0;
    h = ((int (CALL *)(word, const void *, text **, int, int, int *))methods[5])(object, none, &name, 1, 0x400, &member);
    if (h == 0) h = ((int (CALL *)(word, int, const void *, int, int, params *, variant *, void *, void *))methods[6])(object, member, none, 0x400, 1, &p, &r, 0, 0);
    return h == 0 ? r.v.i : h;
}

static int CALL run(job *j)
{
    static text add[] = {'A', 'd', 'd', 0}, thread[] = {'G', 'e', 't', 'T', 'h', 'r', 'e', 'a', 'd', 0}, mains[] = {'G', 'e', 't', 'M', 'a', 'i', 'n', 's', 0};
    static text keep[] = {'K', 'e', 'e', 'p', 0}, work[] = {'W', 'o', 'r', 'k', 0};
    word object = 0;
    int i;
    CoInitializeEx(0, j->model);
    j->error = CoCreateInstance(id, 0, 1, (void *)id_dispatch, &object);
    if (j->error == 0) {
        j->own_thread = call(object, thread, 0) == GetCurrentThreadId();
        j->mains = call(object, mains, 0);
        SetEvent(ready[j->number]);
        WaitForMultipleObjects(1, &go, 1, 20000);
        for (i = 0; i < 100; i++) j->count = call(object, add, 1);
        for (i = 0; i < 3; i++) j->kept = call(object, keep, 7);
        j->work = call(object, work, 20000);
        ((int (CALL *)(word))(*(word **)object)[2])(object);
    } else {
        SetEvent(ready[j->number]);
    }
    CoUninitialize();
    return 0;
}

/* the first thread has the messages of its apartment while it waits */
static void wait(word *handles, int count)
{
    word message[8];
    int r;
    while ((r = MsgWaitForMultipleObjects(count, handles, 0, 20000, 0xFF)) != 258) {
        if (r < count) {
            CloseHandle(handles[r]);
            handles[r] = handles[--count];
            if (count == 0) return;
        }
        while (PeekMessageW(message, 0, 0, 0, 1)) DispatchMessageW(message);
    }
}

/* the results have 8 numbers for each thread */
int run_threads(int *class_id, int *models, int count, job *jobs)
{
    word threads[8];
    int i;
    for (i = 0; i < 4; i++) id[i] = class_id[i];
    go = CreateEventW(0, 1, 0, 0);
    for (i = 0; i < count; i++) {
        jobs[i].model = models[i];
        jobs[i].number = i;
        ready[i] = CreateEventW(0, 1, 0, 0);
        threads[i] = CreateThread(0, 0, (void *)run, &jobs[i], 0, 0);
    }
    wait(ready, count);
    SetEvent(go);
    wait(threads, count);
    CloseHandle(go);
    return count;
}