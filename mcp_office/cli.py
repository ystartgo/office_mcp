import json
import sys
from .com_bootstrap import start_word, start_excel, start_powerpoint, OfficeError

def _out(obj):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False))
    sys.stdout.flush()

def main():
    args = sys.argv[1:]
    cmd = args[0] if args else "probe"
    try:
        if cmd == "probe":
            v1, _ = start_word(False)
            v2, _ = start_excel(False)
            v3, _ = start_powerpoint(False)
            _out({"ok": True, "word": v1, "excel": v2, "powerpoint": v3})
        elif cmd == "probe-word":
            v, _ = start_word(False)
            _out({"ok": True, "word": v})
        elif cmd == "probe-excel":
            v, _ = start_excel(False)
            _out({"ok": True, "excel": v})
        elif cmd == "probe-ppt":
            v, _ = start_powerpoint(False)
            _out({"ok": True, "powerpoint": v})
        else:
            _out({"ok": False, "error": "unknown command"})
    except OfficeError as e:
        _out({"ok": False, "error": str(e)})

if __name__ == "__main__":
    main()

