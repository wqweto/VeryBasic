extern int shared[8];
int other_value = 1000;
int other(int x) { return x + shared[2]; }
