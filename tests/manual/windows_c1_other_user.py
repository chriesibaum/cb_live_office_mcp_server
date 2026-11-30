"""C1 manual check: another Windows user cannot connect to the daemon pipe.

1. As user A:   cb-live-office daemon run --idle-timeout 0
                cb-live-office daemon status      (note the "socket:" pipe name)
2. As user B:   runas /user:B "cmd /k py -3.12 tests\\manual\\windows_c1_other_user.py \\\\.\\pipe\\cb-live-office-…"
                (or run it in a session logged in as B)

Pass: prints "PASS: access denied". Also run it as user A for contrast: it
prints "connected" (A's own pipe is reachable).
Uses only the standard library, so it needs no install for user B.
"""

import sys


def main() -> int:
    if len(sys.argv) != 2:
        print(__doc__)
        return 2
    pipe = sys.argv[1]
    try:
        with open(pipe, "r+b", buffering=0) as f:
            f.write(b'{"id": 1, "method": "ping", "params": {}}\n')
            print("connected:", f.readline().decode().strip())
            result = 1
    except PermissionError:
        print("PASS: access denied")
        result = 0
    except FileNotFoundError:
        print("no such pipe (is the daemon running as the other user?)")
        result = 2
    return result


if __name__ == "__main__":
    sys.exit(main())
