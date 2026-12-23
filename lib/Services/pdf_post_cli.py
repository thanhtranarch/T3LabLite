# -*- coding: utf-8 -*-
"""python -I pdf_post_cli.py <request.json>: run one pdf_post request outside Revit.

Writes <request.json>.result.json (atomic): the result dict, or {'error': text}.
Test: lite_guard/test_pdf_post_cli.py."""
import json
import os
import sys


def main(argv):
    lib = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if lib not in sys.path:
        sys.path.insert(0, lib)
    request_path = argv[0]
    try:
        with open(request_path, encoding='utf-8') as f:
            request = json.load(f)
        # Loaded by path: `import Services` would run the package's __init__.
        import importlib.util
        spec = importlib.util.spec_from_file_location(
            't3lab_pdf_post', os.path.join(lib, 'Services', 'pdf_post.py'))
        pdf_post = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(pdf_post)
        result = pdf_post.run_request(request)
    except Exception as ex:
        result = {'error': '{}: {}'.format(type(ex).__name__, ex)}
    tmp = request_path + '.result.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False)
    os.replace(tmp, request_path + '.result.json')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
