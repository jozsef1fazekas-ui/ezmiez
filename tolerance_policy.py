"""Shared, deterministic DCL specification policy for Cpk and Gage R&R."""
from dataclasses import dataclass, field
from pathlib import Path
import csv
import json
import math
import re

CONFIG_NAME = 'tolerance_config.json'
ABSOLUTE_LIMIT_PATTERNS = (r'D\d+_TI_INTE', r'D\d+_TAIL_INTE', r'D\d+_TAIL_WAVE')
PERCENT_NO_LIMIT = -1.0
MISSING = {'', '-', 'nan', 'n/a', 'none', 'null'}
NUMBER = r'[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?'
SCALAR = re.compile(rf'({NUMBER})(?:\s*([A-Za-zµμΩΩ°%]+))?')
LIMIT = re.compile(rf'({NUMBER})\s*(%)?')


@dataclass(frozen=True)
class Spec:
    mode: str
    lsl: object
    usl: object
    reason: str
    review: bool = False


@dataclass(frozen=True)
class Policy:
    default_numeric_mode: str = 'percent'
    absolute_patterns: tuple = ABSOLUTE_LIMIT_PATTERNS
    relative_patterns: tuple = ()
    name_overrides: dict = field(default_factory=dict)
    index_overrides: dict = field(default_factory=dict)


def _mode(value, allow_strict=False):
    if not isinstance(value, str):
        raise ValueError(f'Invalid tolerance mode: {value!r}')
    value = value.strip().lower()
    if value == 'relative':
        value = 'percent'
    if value not in ('absolute', 'percent') and not (allow_strict and value == 'require_explicit'):
        raise ValueError(f'Invalid tolerance mode: {value!r}')
    return value


def load_policy(path=None):
    if path is None:
        return Policy()
    path = Path(path)
    with path.open(encoding='utf-8-sig') as f:
        data = json.load(f)
    allowed = {'default_numeric_mode', 'absolute_patterns', 'relative_patterns', 'name_overrides', 'index_overrides'}
    if not isinstance(data, dict) or set(data) - allowed:
        raise ValueError(f'{path}: unexpected tolerance configuration keys')
    def patterns(key, default):
        values = data.get(key, list(default))
        if not isinstance(values, list) or not all(isinstance(x, str) for x in values):
            raise ValueError(f'{key} must be a list of regular expressions')
        for pattern in values:
            re.compile(pattern)
        return tuple(values)
    names = data.get('name_overrides', {})
    indices = data.get('index_overrides', {})
    if not isinstance(names, dict) or not isinstance(indices, dict):
        raise ValueError('Overrides must be JSON objects')
    normalized = {}
    for name, mode in names.items():
        key = name.strip().casefold()
        if not key or key in normalized:
            raise ValueError(f'Empty or duplicate test name override: {name!r}')
        normalized[key] = _mode(mode)
    indexed = {}
    for index, mode in indices.items():
        if not re.fullmatch(r'[1-9][0-9]*', index):
            raise ValueError(f'Index override must be a positive 1-based integer: {index!r}')
        indexed[int(index)] = _mode(mode)
    return Policy(_mode(data.get('default_numeric_mode', 'percent'), True),
                  patterns('absolute_patterns', ABSOLUTE_LIMIT_PATTERNS),
                  patterns('relative_patterns', ()), normalized, indexed)


def resolve_policy(root, config_path=None):
    path = Path(config_path) if config_path is not None else Path(root) / CONFIG_NAME
    if config_path is not None or path.exists():
        policy = load_policy(path)
        print(f'Tolerance configuration: {path.resolve()}')
    else:
        policy = Policy()
        print('Tolerance configuration: built-in Cpk convention (numeric nominal = relative %)')
    print(f'Default numeric tolerance mode: {policy.default_numeric_mode}')
    return policy


def scalar(raw):
    m = SCALAR.fullmatch(str(raw).strip())
    if not m:
        return None, ''
    n = float(m[1])
    if not math.isfinite(n):
        raise ValueError(f'Nonfinite numeric value: {raw!r}')
    return n, (m[2] or '').replace('μ', 'µ').replace('Ω', 'Ω')


def parse_limit(raw):
    if str(raw).strip().lower() in MISSING:
        return None, False
    m = LIMIT.fullmatch(str(raw).strip())
    if not m:
        raise ValueError(f'Invalid limit: {raw!r}')
    n = float(m[1])
    if not math.isfinite(n):
        raise ValueError(f'Nonfinite limit: {raw!r}')
    return n, bool(m[2])


def configured_mode(index, name, policy):
    if index in policy.index_overrides:
        return policy.index_overrides[index], 'index override'
    if name.strip().casefold() in policy.name_overrides:
        return policy.name_overrides[name.strip().casefold()], 'name override'
    a = any(re.fullmatch(p, name, re.I) for p in policy.absolute_patterns)
    b = any(re.fullmatch(p, name, re.I) for p in policy.relative_patterns)
    if a and b:
        raise ValueError(f'Conflicting absolute and relative patterns for {name}')
    if a or b:
        return ('absolute' if a else 'percent'), 'configured name pattern'
    return None, ''


def calculate_spec(index, name, nominal, lower, upper, policy=None):
    """Use test metadata only; relative means percentage of nominal magnitude."""
    policy = policy if policy is not None else Policy()
    lo, lp = parse_limit(lower)
    hi, hp = parse_limit(upper)
    n, _ = scalar(nominal)
    mode, reason = configured_mode(index, name, policy)
    if mode is None and nominal.strip().lower() == 'nom_nom':
        mode, reason = 'absolute', 'nom_nom convention'
    if lp or hp:
        if mode == 'absolute':
            raise ValueError('Explicit % conflicts with absolute configuration')
        mode, reason = 'percent', 'explicit % marker'
    if lo is None and hi is None:
        return Spec('none', None, None, 'both limits missing')
    if mode is None:
        if n is None:
            return Spec('none', None, None, 'nonnumeric nominal; raw limits retained')
        if policy.default_numeric_mode == 'require_explicit':
            raise ValueError('Unclassified tolerance; set a name/index override or pattern in tolerance_config.json')
        mode, reason = policy.default_numeric_mode, 'configured numeric default'
    if mode == 'absolute':
        lsl, usl = lo, hi
    elif mode == 'percent':
        if n is None:
            raise ValueError('Percentage tolerance requires a scalar nominal')
        for x in (lo, hi):
            if x is not None and x != PERCENT_NO_LIMIT and x < 0:
                raise ValueError('Negative percentage magnitude (except -1 sentinel)')
        lsl = None if lo is None or lo == PERCENT_NO_LIMIT else n - abs(n)*(lo/100)
        usl = None if hi is None or hi == PERCENT_NO_LIMIT else n + abs(n)*(hi/100)
    else:
        raise ValueError(f'Invalid tolerance mode: {mode!r}')
    if any(x is not None and not math.isfinite(x) for x in (lsl, usl)):
        raise ValueError('Nonfinite calculated specification')
    if lsl is not None and usl is not None and lsl > usl:
        raise ValueError('Calculated LSL exceeds USL')
    if lsl is not None and usl is not None and lsl == usl:
        return Spec(mode, lsl, usl, reason + '; zero-width specification', True)
    return Spec(mode, lsl, usl, reason)


def write_limit_audit(path, metadata, specs):
    with Path(path).open('w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(['index', 'characteristic', 'nominal', 'raw_lcl', 'raw_ucl',
                         'mode', 'lsl', 'usl', 'review_required', 'reason'])
        for index, ((name, nominal, lower, upper), spec) in enumerate(zip(metadata, specs), 1):
            writer.writerow([index, name, nominal, lower, upper, spec.mode, spec.lsl,
                             spec.usl, 'YES' if spec.review else '', spec.reason])


def check_review(specs, accept_inferred=False):
    count = sum(s.review for s in specs)
    if count:
        print(f'WARNING: {count} zero-width specifications; tolerance-based indices may be invalid.')
        if not accept_inferred:
            raise ValueError('Review the limit audit and correct the tolerance configuration, or use --accept-inferred to retain intentional zero-width limits. No new workbooks generated.')
