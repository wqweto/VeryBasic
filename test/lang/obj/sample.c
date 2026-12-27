#include <string.h>
#include <stdlib.h>
#include <math.h>
#include <windows.h>

int counter = 5;
static int calls;
int shared[8];
extern int other_value;
int other(int x);

int add(int a, int b) { return a + b; }
int __stdcall sub(int a, int b) { calls++; return a - b; }
double scale(double x, float y) { return x * y + sqrt(x); }
__int64 __stdcall mul64(__int64 a, int b, int d) { return a * b / d; }
int next(void) { return ++counter + calls * 100; }

unsigned int hash(const unsigned char *p, int n)
{
    static const unsigned int table[4] = { 1, 31, 961, 29791 };
    unsigned int h = 0; int i;
    for (i = 0; i < n; i++)
        h = h * 33 + p[i] * table[i & 3];
    return h;
}

int __stdcall format(wchar_t *to, int value)
{
    char text[8000];
    int i;
    memset(text, 0, sizeof(text));
    _itoa(value, text, 10);
    strcat(text, " ansi");
    for (i = 0; text[i]; i++)
        to[i] = text[i];
    return i;
}

typedef int (__cdecl *COMPARE)(const void *, const void *);
void sort(int *p, int n, COMPARE f) { qsort(p, n, sizeof(int), f); }
int use_other(int x) { shared[2] = x; return other(x) + other_value; }
int text_length(const wchar_t *p) { return lstrlenW(p); }
int round_down(double x) { return (int)x; }
int choose(int x)
{
    switch (x) {
    case 0: return 11;
    case 1: return 22;
    case 2: return 33;
    case 3: return 44;
    case 4: return 55;
    default: return -1;
    }
}
