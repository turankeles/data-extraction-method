#!/usr/bin/env python3
"""Read-only inventory of historical archival-data research projects.

Scans source files without executing them or deserializing data. Writes only
reports to --out. Python 3.9+; optional pypdf for PDF page counts.
"""
import argparse
import ast
import csv
import hashlib
import json
import os
import re
import warnings
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path, PureWindowsPath

SKIP = {'.git', '.svn', '__pycache__', '.ipynb_checkpoints', 'site-packages',
        'node_modules', '.venv', 'venv', 'env',
        '.mypy_cache', '.pytest_cache', '.ruff_cache', 'conda-meta'}
CODE = {'.py', '.ipynb', '.r', '.rmd', '.ps1'}
DATA = {'.csv', '.tsv', '.xlsx', '.xls', '.xlsm', '.parquet', '.feather', '.json',
        '.jsonl', '.joblib', '.pkl', '.pickle', '.sav', '.dta', '.rds', '.sqlite',
        '.sqlite3', '.db', '.npy', '.npz', '.txt', '.yaml', '.yml'}
IMAGES = {'.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp'}
PATTERNS = {
    'tesseract_ocr': r'\b(?:pytesseract|tesseract|image_to_string|image_to_data)\b',
    'pdf_rendering': r'\b(?:pdf2image|convert_from_path|convert_from_bytes|fitz|pymupdf|pypdf|pdfplumber)\b',
    'image_preprocessing': r'\b(?:cv2|deskew|binariz\w*|threshold|rotate|crop|ImageEnhance|ImageOps)\b',
    'ai_gemini': r'\b(?:gemini[\w.\-]*|google\.generativeai|google\.genai|genai|GenerativeModel|generate_content)\b',
    'ai_openai': r'\b(?:openai|ChatCompletion|gpt-[\w.\-]+|responses\.create|chat\.completions\.create)\b',
    'ai_other': r'\b(?:anthropic|claude[\w.\-]*|ollama|transformers|mistral)\b',
    'prompt': r'\b(?:prompt\w*|system_instruction|system_prompt)\b',
    'table_parsing': r'\b(?:literal_eval|json\.loads|read_html|tabula|camelot|extract_table|splitlines)\b',
    'page_audit': r'\b(?:page_check\w*|missing_pages|selected_pages|summary_pages|problematic_pages|rotation_dict)\b',
    'financial': r'\b(?:yil_yatirimi\w*|project_tutar\w*|parant\w*|investment\w*|subtotal\w*)\b',
    'geographic': r'\b(?:ProvinceDistrictData|dist_prov_mapping|prov_dist_mapping|abbreviations|unidecode|province\w*|ilce)\b',
    'metadata': r'\b(?:sekt[oö]r|proje\s+sahibi|sector\w*|project_owner\w*|subject_tess)\b',
    'integration': r'\b(?:merge|concat|join|groupby|drop_duplicates|df_all)\b',
    'validation': r'\b(?:accuracy_score|f1_score|precision_score|recall_score|confusion_matrix|gold_standard|validation|validate\w*)\b',
    'custom_package': r'\b\w+packages\b',
}
PATTERNS = {k: re.compile(v, re.I) for k, v in PATTERNS.items()}
MODEL = re.compile(r'\b(?:gemini-\d[\w.\-]*|gpt-\d[\w.\-]*|claude-[\w.\-]+|o[134](?:-mini|-preview)?(?:-\d{4}-\d{2}-\d{2})?)\b', re.I)
EXTS = '|'.join(sorted((x[1:] for x in DATA | CODE | IMAGES | {'.pdf'}), key=len, reverse=True))
# Static file references only; dynamic paths remain visible as unresolved templates.
REF = re.compile(r'''(?P<q>["'])(?P<path>[^"'\r\n]{1,500}\.(?:''' + EXTS + r'''))(?P=q)''', re.I)
CALL = re.compile(r'\b(?P<call>read_csv|read_excel|read_parquet|read_json|read_pickle|read_table|load|loads|open|to_csv|to_excel|to_parquet|to_json|to_pickle|dump|save|savefig|convert_from_path|PdfReader)\s*\(', re.I)
SENSITIVE = re.compile(r'(?i)(?:api[_-]?key|password|secret|credential|access[_-]?token|authorization|bearer|\.env\b|https?://|[?&]token=)')
YEAR = re.compile(r'(?<!\d)(?:19[5-9]\d|20[0-3]\d)(?!\d)')


def years(s):
    return ';'.join(sorted(set(YEAR.findall(str(s)))))


def timestamp(t):
    return datetime.fromtimestamp(t, timezone.utc).isoformat(timespec='seconds')


def report(out, name, rows, fields):
    with (out / name).open('w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')
        writer.writeheader()
        for row in rows:
            # Prevent spreadsheet formula injection when reports are opened in Excel.
            writer.writerow({k: ("'" + v if isinstance(v, str) and v.startswith(('=', '+', '-', '@', '\t', '\r')) else v) for k, v in row.items()})


def extract_prompts(source, cell):
    """Recover static prompt metadata only, never prompt content."""
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", SyntaxWarning)
            warnings.simplefilter("ignore", DeprecationWarning)
            tree = ast.parse(source)
    except (SyntaxError, ValueError):
        return []
    result = []
    for node in ast.walk(tree):
        if isinstance(node, (ast.Assign, ast.AnnAssign)):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            for t in targets:
                if not isinstance(t, ast.Name) or 'prompt' not in t.id.lower():
                    continue
                val = node.value
                if isinstance(val, ast.Constant) and isinstance(val.value, str):
                    s = val.value
                    result.append({'cell': cell, 'line': node.lineno, 'variable': t.id,
                                   'characters': len(s), 'sha256': hashlib.sha256(s.encode()).hexdigest(), 'kind': 'literal'})
                elif isinstance(val, ast.JoinedStr):
                    s = ast.get_source_segment(source, val) or ''
                    result.append({'cell': cell, 'line': node.lineno, 'variable': t.id,
                                   'characters': len(s), 'sha256': hashlib.sha256(s.encode()).hexdigest(), 'kind': 'f-string source'})
    return result


def examine_source(path):
    if path.suffix.lower() == '.ipynb':
        obj = json.loads(path.read_text(encoding='utf-8-sig'))
        cells = obj.get('cells', [])
        sources = [(i + 1, ''.join(c.get('source', []))) for i, c in enumerate(cells) if c.get('cell_type') == 'code']
        output_types = Counter(o.get('output_type', 'unknown') for c in cells for o in c.get('outputs', []))
        stats = {'total_cells': len(cells), 'code_cells': len(sources),
                 'executed_cells': sum(c.get('execution_count') is not None for c in cells if c.get('cell_type') == 'code'),
                 'saved_outputs': sum(output_types.values()), 'saved_errors': output_types.get('error', 0),
                 'output_types': json.dumps(output_types, sort_keys=True)}
    else:
        sources = [(0, path.read_text(encoding='utf-8-sig', errors='replace'))]
        stats = {'total_cells': '', 'code_cells': '', 'executed_cells': '', 'saved_outputs': '', 'saved_errors': '', 'output_types': ''}
    return sources, stats


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--root', required=True, type=Path, help='Existing dissertation project folder')
    ap.add_argument('--out', required=True, type=Path, help='Separate folder for inventory CSVs')
    ap.add_argument('--skip-pdf-count', action='store_true', help='Do not open PDFs for page counts')
    ap.add_argument('--max-code-mb', type=int, default=100, help='Skip code files larger than this size (default 100 MB)')
    args = ap.parse_args()
    root, out = args.root.resolve(), args.out.resolve()
    if not root.is_dir():
        ap.error(f'Root does not exist or is not a directory: {root}')
    if root == out or root in out.parents:
        ap.error('Use an output folder outside the scanned root, to keep source files untouched.')
    out.mkdir(parents=True, exist_ok=True)
    reader = None
    if not args.skip_pdf_count:
        try:
            from pypdf import PdfReader
            reader = PdfReader
        except ImportError:
            print('pypdf not installed; PDF page counts will be blank. Install with: python -m pip install pypdf')
    files, code_rows, deps, prompts, errors, pdfs, data = [], [], [], [], [], [], []
    image_folders = defaultdict(Counter)
    def walk_error(e):
        errors.append({'path': str(getattr(e, 'filename', '')), 'stage': 'walk', 'error_type': type(e).__name__})
    print(f'Scanning {root}', flush=True)
    for folder, dirs, names in os.walk(root, followlinks=False, onerror=walk_error):
        base = Path(folder)
        dirs[:] = sorted(d for d in dirs if d.lower() not in SKIP and not d.lower().endswith(('_env', '-env'))
                         and not (base / d).is_symlink() and not (base / d / 'pyvenv.cfg').is_file()
                         and not (hasattr(os.path, 'isjunction') and os.path.isjunction(base / d)))
        for name in sorted(names):
            p = base / name
            ext = p.suffix.lower()
            if p.is_symlink() or p.resolve() == Path(__file__).resolve() or SENSITIVE.search(name) or name.startswith('~$'):
                continue
            if ext not in CODE | DATA | IMAGES | {'.pdf'}:
                continue
            try:
                st = p.stat()
                rel = str(p.relative_to(root))
                row = {'path': rel, 'filename': name, 'extension': ext, 'size_bytes': st.st_size,
                       'modified_utc': timestamp(st.st_mtime), 'year_candidates': years(rel)}
                if ext in IMAGES:
                    c = image_folders[(str(p.parent.relative_to(root)), ext)]
                    c['count'] += 1; c['bytes'] += st.st_size
                    continue
                row['category'] = 'code' if ext in CODE else 'pdf' if ext == '.pdf' else 'data'
                files.append(row)
                if ext in DATA:
                    data.append(row.copy())
                    continue
                if ext == '.pdf':
                    pr = dict(row, pages='', page_count_status='not_requested' if args.skip_pdf_count else 'pypdf_unavailable')
                    if reader:
                        try:
                            with p.open('rb') as f:
                                pr['pages'] = len(reader(f, strict=False).pages)
                            pr['page_count_status'] = 'ok'
                        except Exception as e:
                            pr['page_count_status'] = type(e).__name__
                            errors.append({'path': rel, 'stage': 'pdf_count', 'error_type': type(e).__name__})
                    pdfs.append(pr)
                    continue
                if st.st_size > args.max_code_mb * 1024**2:
                    errors.append({'path': rel, 'stage': 'source_size_limit', 'error_type': 'SkippedLargeFile'})
                    continue
                sources, stats = examine_source(p)
                tags, models, refs, calls = Counter({tag: 0 for tag in PATTERNS}), set(), set(), Counter()
                for cell, source in sources:
                    for tag, pattern in PATTERNS.items():
                        tags[tag] += len(pattern.findall(source))
                    models.update(MODEL.findall(source))
                    calls.update(m.group('call') for m in CALL.finditer(source))
                    for m in REF.finditer(source):
                        ref = m.group('path')
                        if SENSITIVE.search(ref) or '\n' in ref or len(ref) > 300:
                            continue
                        line = source.count('\n', 0, m.start()) + 1
                        prefix = source[max(0, m.start()-180):m.start()]
                        before = list(CALL.finditer(prefix))
                        call = before[-1].group('call') if before else ''
                        direction = ('write_candidate' if call.startswith('to_') or call in {'dump','save','savefig'} else
                                     'read_candidate' if call.startswith('read_') or call in {'load','convert_from_path','PdfReader'} else 'unknown')
                        refs.add(ref)
                        deps.append({'source_path': rel, 'cell': cell, 'line': line, 'reference': ref,
                                     'nearby_call': call, 'direction_hint': direction})
                    if ext in {'.py', '.ipynb'}:
                        prompts.extend(dict(r, source_path=rel) for r in extract_prompts(source, cell))
                score = sum(1 for k in ('tesseract_ocr','pdf_rendering','image_preprocessing','ai_gemini','ai_openai','ai_other','page_audit','table_parsing','custom_package') if tags[k])
                code_rows.append(dict(row, **stats, relevance_score=score, model_mentions=';'.join(sorted(models)),
                                      static_file_references=len(refs), io_calls=';'.join(f'{k}:{v}' for k,v in sorted(calls.items())), **tags))
            except Exception as e:
                errors.append({'path': str(p.relative_to(root)), 'stage': 'inventory', 'error_type': type(e).__name__})
    # Resolve only references to inventoried file names; never open referenced paths.
    by_name = defaultdict(list)
    by_rel = {r['path'].replace('\\','/').casefold(): r['path'] for r in files}
    for row in files:
        by_name[row['filename'].casefold()].append(row['path'])
    for d in deps:
        ref = d['reference'].replace('\\', '/')
        name = PureWindowsPath(d['reference']).name.casefold()
        rel_candidate = str(Path(d['source_path']).parent / ref).replace('\\','/').casefold()
        # Exact suffix match for full Windows paths within scanned root; otherwise basename.
        match = by_rel.get(ref.casefold()) or by_rel.get(rel_candidate)
        candidates = by_name.get(name, [])
        if match:
            found, status = [match], 'relative_path_match'
        elif len(candidates) == 1:
            found, status = candidates, 'unique_basename_candidate'
        elif candidates:
            found, status = candidates, 'ambiguous_basename'
        else:
            found, status = [], 'not_found_or_dynamic'
        d.update(match_status=status, candidate_count=len(found), candidate_paths=' | '.join(found[:10]))
    code_rows.sort(key=lambda r: (-r['relevance_score'], -r.get('tesseract_ocr', 0), r['path']))
    common = ['path','filename','extension','size_bytes','modified_utc','year_candidates','category']
    code_fields = common + ['relevance_score','model_mentions','total_cells','code_cells','executed_cells','saved_outputs','saved_errors','output_types','static_file_references','io_calls'] + list(PATTERNS)
    report(out, 'project_inventory.csv', files, common)
    report(out, 'code_inventory.csv', code_rows, code_fields)
    report(out, 'notebook_inventory.csv', [r for r in code_rows if r['extension']=='.ipynb'], code_fields)
    report(out, 'data_inventory.csv', data, common)
    report(out, 'pdf_inventory.csv', pdfs, common + ['pages','page_count_status'])
    report(out, 'pipeline_dependencies.csv', deps, ['source_path','cell','line','reference','nearby_call','direction_hint','match_status','candidate_count','candidate_paths'])
    report(out, 'prompt_inventory.csv', prompts, ['source_path','cell','line','variable','characters','sha256','kind'])
    report(out, 'image_folder_inventory.csv', [dict(folder=k[0], extension=k[1], **v) for k,v in sorted(image_folders.items())], ['folder','extension','count','bytes'])
    report(out, 'scan_errors.csv', errors, ['path','stage','error_type'])
    summary = {'root': str(root), 'generated_utc': datetime.now(timezone.utc).isoformat(),
               'inventoried_files_excluding_images': len(files), 'code_files_analyzed': len(code_rows),
               'notebooks_analyzed': sum(r['extension']=='.ipynb' for r in code_rows), 'data_files': len(data),
               'pdf_files': len(pdfs), 'pdfs_counted': sum(r['page_count_status']=='ok' for r in pdfs),
               'pdf_pages_raw_sum': sum(r['pages'] for r in pdfs if isinstance(r['pages'], int)),
               'image_files': sum(v['count'] for v in image_folders.values()), 'static_file_reference_occurrences': len(deps),
               'prompt_assignments_detected': len(prompts), 'scan_errors': len(errors),
               'notes': ['PDF page sum includes duplicates and intermediate PDFs; not a unique corpus count.',
                         'Years are filename/path candidates, not verified coverage.',
                         'Code markers and dependency links are heuristic, not proof of execution or data lineage.',
                         'Saved output counts are metadata only; raw outputs, prompts and keys are not exported.',
                         'Data files are inventoried by metadata only; no pickle or Joblib deserialization.']}
    (out / 'inventory_summary.json').write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding='utf-8')
    print(json.dumps(summary, indent=2, ensure_ascii=False), flush=True)
    print(f'\nReports written to: {out}', flush=True)

if __name__ == '__main__':
    main()
