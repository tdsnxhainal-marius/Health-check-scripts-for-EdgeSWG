#!/usr/bin/env python3
"""Summarize usage/throughput metrics from a directory of ProxySG SysInfo files into Excel.

Vibe coded in Claude by Jim Taft (james.taft@broadcom.com). Please let me know if you have any requests for features of if you found any bugs.

Requires: pip install openpyxl

Usage:
    python ProxySGHealthCheck.py [inputs ...] [--output report.xlsx] [--pattern "*.txt"]

Each entry in [inputs] may be a directory (scanned for matching files), a plain-text
SysInfo file, a .zip archive (one or more SysInfo files inside), or a .gz/.gzip
compressed SysInfo file. Defaults to the script's own directory if omitted.

Changelog:
1.1  
-Added support for .zip and .gz files.  The script will unzip then look at any .txt files. 
-Added a check to .txt files to see if there is a serial number. If not, it skips the file.
-Made a Powershell version of the script for people that can't use Python.  It's slower, but has the same functionality.
"""

import argparse
import gzip
import io
import re
import sys
import zipfile
from itertools import zip_longest
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Missing dependency 'openpyxl'. Install it with: pip install openpyxl")

SCRIPT_DIR = Path(__file__).resolve().parent

TREND_LINE_RE = re.compile(
    r'^(?P<metric>.+?)~(?P<period>hourly|daily15minute|daily|weekly|monthly|yearly)'
    r'@[^\[]*\[\d+\]\((?P<count>\d+),\s*(?P<interval>\d+)\):\s*(?P<values>.*)$'
)
MODEL_RE = re.compile(r'^Model:\s*(.+)$')
IDENTIFIER_RE = re.compile(r'^Appliance identifier is\s*(.+)$')
SERIAL_RE = re.compile(r'^Serial number is\s*(.+)$')
VERSION_RE = re.compile(r'^Version:\s*(.+)$')
CPU_CORES_RE = re.compile(r'^Number of cores:\s*(\d+)')
RAM_RE = re.compile(r'^RAM:\s*(\d+)\s*MB')
HOSTNAME_RE = re.compile(r'^hostname\s+(\S+)$')
MAX_WORKERS_RE = re.compile(r'^HTTP_MAIN_0090\s+(\d+)')
CURRENT_WORKERS_RE = re.compile(r'^HTTP_MAIN_0091\s+(\d+)')
ACTIVE_HIGH_WATER_RE = re.compile(r'^HTTP_MAIN_0103\s+(\d+)')
FULL_CONN_QUEUE_RE = re.compile(r'^TCP1\.186\s+(\d+)')
CERT_CACHE_TIMEOUT_RE = re.compile(r'^proxy set-cert-cache-timeout\s+(\d+)')
DEFAULT_CERT_CACHE_TIMEOUT = 2
TCP1_DNS_RE = re.compile(r'^TCP1\.(322|323|327|343|344|345)\s+(\d+)')
TCP1_ERR_RE = re.compile(r'^TCP1\.(59|60)\s+(\d+)')
ICAP_SERVICE_BYTES_RE = re.compile(r'^icap:service:(.+):bytes_sent$')
ICAP_TXN_RE = re.compile(
    r'^icap:service:(?P<service>.+):'
    r'(?P<kind>successful_transaction_count|failed_transaction_count|queued_transaction_count)'
    r'~monthly@[^\[]*\[\d+\]\(\d+,\s*\d+\):\s*(?P<values>.*)$'
)
ICAP_TXN_KINDS = ('successful_transaction_count', 'failed_transaction_count', 'queued_transaction_count')

DNS_DWELL_MS_METRIC = 'http:dwell:ms:dns'
DNS_DWELL_COUNT_METRIC = 'http:dwell:count:dns'

DIAGNOSTIC_HEADERS = ['Max Workers', 'Current Client Workers', 'Client Worker Active High Water',
                       'Interface Errors', 'Full Connection Queue', 'Cert Cache Timeout',
                       'Delete on Abandonment', 'DNS % of Bad Name Responses', 'DNS Server Failures',
                       'Peak DNS Response Time (ms)']

# sub-column label -> info dict key, grouped by ICAP method for the "ICAP" sheet
ICAP_TXN_COLUMNS = {
    'REQMOD': [
        ('Successful', 'reqmod_successful_transaction_count'),
        ('Failed', 'reqmod_failed_transaction_count'),
        ('Queued', 'reqmod_queued_transaction_count'),
    ],
    'RESPMOD': [
        ('Successful', 'respmod_successful_transaction_count'),
        ('Failed', 'respmod_failed_transaction_count'),
        ('Queued', 'respmod_queued_transaction_count'),
    ],
}

# window label -> PDM trend period name
PERIODS = {'Hour': 'hourly', 'Day': 'daily15minute', 'Week': 'weekly'}

# (label, PDM metric name, kind)
METRICS = [
    ('CPU Utilization', 'system:cpu-usage', 'percent'),
    ('Memory Utilization', 'system:memory-usage', 'percent'),
    ('HTTPS Forward Proxy Decrypted Client Throughput',
     'svc:proxy:HTTPS Forward Proxy:intercepted_client_bytes', 'bytes'),
    ('TLS Undecrypted Client Throughput', 'svc:proxy:SSL:intercepted_client_bytes', 'bytes'),
    ('HTTP Intercepted Client Throughput', 'svc:proxy:HTTP:intercepted_client_bytes', 'bytes'),
    ('Peak Client Intercepted Bandwidth', 'svc:ds:service:intercepted_client_bytes', 'bytes'),
    ('Peak Server Intercepted Bandwidth', 'svc:ds:service:intercepted_server_bytes', 'bytes'),
    ('Peak Bypassed Bandwidth', 'svc:ds:service:bypassed_bytes', 'bytes'),
    ('Peak Intercepted Connections', 'svc:ds:proxy:peak_active_intercepted_connections', 'raw'),
]

# (label, PDM metric name, kind) for the throughput groups on the "ICAP" sheet
ICAP_METRICS = [
    ('REQMOD Peak Bytes Transferred', '__reqmod_bytes__', 'bytes'),
    ('RESPMOD Peak Bytes Transferred', '__respmod_bytes__', 'bytes'),
]

UNIT_SUFFIX = {'percent': '%', 'bytes': 'Mbps', 'raw': 'count'}

AVERAGING_EXPLANATION = (
    'Hour/Day/Week are averages of the 3 highest periods during that time frame. \n'
    'Hour = per 1 minute interval\n'
    'Day = per 15 minute interval\n'
    'Week = per 6 hour interval\n'
    'Max is the highest value during any timeframe, not averaged.'
)
# header text -> (comment text, author), carried over from annotations added by hand in Excel
HEADER_COMMENTS = {
    'Current Client Workers': (
        'The total number of client workers created, but not necessarily active.\n', 'Jim'),
    'Client Worker Active High Water': (
        "High water mark of active client workers since reboot. An appliance is overloaded "
        "and can't accept new connections if this exceeds the max workers number.\n", 'Jim'),
    'Interface Errors': (
        'Input/Output errors from all interfaces added together.\n', 'Jim'),
    'Full Connection Queue': (
        'The number of connections that were not accepted because there were no resources '
        'available. This can happen if an appliance is overloaded or during sudden massive '
        'shifts in traffic by the load balancer.', 'Jim'),
    'Cert Cache Timeout': (
        'This should be 72 hours or more, the default of 2 hours causes frequent emulated '
        'certificate creation.\n', 'Jim'),
    'Delete on Abandonment': (
        'Checks to see if "delete_on_abandonment (yes)" exists in policy. This prevents '
        'finishing the download of a file where the client has disconnected.\n', 'Jim'),
    'DNS % of Bad Name Responses': (
        "The percentage of DNS requests that came back with a response saying the domain "
        "doesn't exist. This is nomally due to captive portal checks.\n", 'Jim'),
    'DNS Server Failures': (
        'All DNS lookup failures due to timeout, server not available, and server errors are '
        'included in this total.', 'Jim'),
    'Peak DNS Response Time (ms)': (
        'The highest average response time for DNS resolution over the past 24 hours. Average '
        'calculated in 15 minute intervals.\n', 'Jim'),
}
for _label, _metric_name, _kind in METRICS + ICAP_METRICS:
    HEADER_COMMENTS[f'{_label} ({UNIT_SUFFIX[_kind]})'] = (AVERAGING_EXPLANATION, 'Jim')


def apply_header_comments(ws, header_rows):
    for row_idx in header_rows:
        for cell in ws[row_idx]:
            entry = HEADER_COMMENTS.get(cell.value)
            if entry:
                text, author = entry
                comment = Comment(text, author)
                comment.width = 320
                comment.height = 140
                cell.comment = comment


def top_n_avg(values, n=3):
    if not values:
        return None
    top = sorted(values, reverse=True)[:n]
    return sum(top) / len(top)


def convert(raw_values, interval, kind):
    if kind == 'percent' or kind == 'raw':
        return list(raw_values)
    if kind == 'bytes':
        return [v * 8 / interval / 1_000_000 for v in raw_values]
    raise ValueError(kind)


def sum_trend_metrics(trend, metric_names):
    """Sum trend value arrays for a set of metric names, per period."""
    result = {}
    for name in metric_names:
        for period, (interval, values) in trend.get(name, {}).items():
            if period not in result:
                result[period] = (interval, list(values))
            else:
                prev_interval, prev_values = result[period]
                summed = [a + b for a, b in zip_longest(prev_values, values, fillvalue=0.0)]
                result[period] = (prev_interval, summed)
    return result


def parse_sysinfo(fh):
    """Return (info dict, trend dict) by reading lines from an open text-mode file object.
    trend[metric][period] = (interval, [values])."""
    info = {'hostname': '', 'model': '', 'version': '',
             'identifier': '', 'serial': '', 'cpu_cores': '', 'ram_gb': '',
             'max_workers': None, 'current_workers': None, 'active_high_water': None,
             'full_conn_queue': None, 'cert_cache_timeout': None, 'delete_on_abandon': False}
    trend = {}
    wanted_metrics = {metric for _, metric, _ in METRICS if not metric.startswith('__')}
    wanted_metrics |= {DNS_DWELL_MS_METRIC, DNS_DWELL_COUNT_METRIC}
    tcp1_dns = {}
    iface_errors_total = 0
    in_opp_services = False
    current_service = None
    reqmod_services = set()
    respmod_services = set()
    icap_txn_totals = {kind: {} for kind in ICAP_TXN_KINDS}

    for line in fh:
        line = line.rstrip('\n')

        if in_opp_services:
            stripped = line.strip()
            if stripped.startswith('URL_Path'):
                in_opp_services = False
            elif stripped and stripped != 'External content analysis services:':
                if line.startswith(' '):
                    if stripped.startswith('Methods:'):
                        for method in stripped.split(':', 1)[1].split(','):
                            method = method.strip().upper()
                            if current_service and method == 'REQMOD':
                                reqmod_services.add(current_service)
                            elif current_service and method == 'RESPMOD':
                                respmod_services.add(current_service)
                else:
                    current_service = stripped
            continue
        if line.strip() == 'URL_Path /OPP/services':
            in_opp_services = True
            continue

        if not info['hostname'] and line.strip().startswith('hostname '):
            m = HOSTNAME_RE.search(line.strip())
            if m:
                info['hostname'] = m.group(1).strip()
                continue
        if not info['model'] and 'Model:' in line:
            m = MODEL_RE.search(line.strip())
            if m:
                info['model'] = m.group(1).strip()
                continue
        if not info['identifier'] and 'Appliance identifier is' in line:
            m = IDENTIFIER_RE.search(line.strip())
            if m:
                info['identifier'] = m.group(1).strip()
                continue
        if not info['serial'] and 'Serial number is' in line:
            m = SERIAL_RE.search(line.strip())
            if m:
                info['serial'] = m.group(1).strip()
                continue
        if not info['version'] and line.strip().startswith('Version: SGOS'):
            m = VERSION_RE.search(line.strip())
            if m:
                info['version'] = m.group(1).strip()
                continue
        if not info['cpu_cores'] and line.strip().startswith('Number of cores:'):
            m = CPU_CORES_RE.search(line.strip())
            if m:
                info['cpu_cores'] = m.group(1).strip()
                continue
        if not info['ram_gb'] and line.strip().startswith('RAM:'):
            m = RAM_RE.search(line.strip())
            if m:
                info['ram_gb'] = round(int(m.group(1)) / 1024)
                continue
        if info['max_workers'] is None and line.strip().startswith('HTTP_MAIN_0090'):
            m = MAX_WORKERS_RE.search(line.strip())
            if m:
                info['max_workers'] = int(m.group(1))
                continue
        if info['current_workers'] is None and line.strip().startswith('HTTP_MAIN_0091'):
            m = CURRENT_WORKERS_RE.search(line.strip())
            if m:
                info['current_workers'] = int(m.group(1))
                continue
        if info['active_high_water'] is None and line.strip().startswith('HTTP_MAIN_0103'):
            m = ACTIVE_HIGH_WATER_RE.search(line.strip())
            if m:
                info['active_high_water'] = int(m.group(1))
                continue
        if info['full_conn_queue'] is None and line.strip().startswith('TCP1.186'):
            m = FULL_CONN_QUEUE_RE.search(line.strip())
            if m:
                info['full_conn_queue'] = int(m.group(1))
                continue
        if info['cert_cache_timeout'] is None and line.strip().startswith('proxy set-cert-cache-timeout'):
            m = CERT_CACHE_TIMEOUT_RE.search(line.strip())
            if m:
                info['cert_cache_timeout'] = int(m.group(1))
                continue
        if not info['delete_on_abandon'] and 'delete_on_abandonment' in line:
            info['delete_on_abandon'] = True
            continue
        if line.strip().startswith('TCP1.'):
            stripped = line.strip()
            m = TCP1_DNS_RE.search(stripped)
            if m:
                tcp1_dns[m.group(1)] = int(m.group(2))
                continue
            m = TCP1_ERR_RE.search(stripped)
            if m:
                iface_errors_total += int(m.group(2))
                continue
        if 'icap:service:' in line and '~monthly@' in line:
            m = ICAP_TXN_RE.match(line.strip())
            if m:
                service = m.group('service')
                kind = m.group('kind')
                values = [float(v) for v in m.group('values').split()]
                icap_txn_totals[kind][service] = icap_txn_totals[kind].get(service, 0) + sum(values)
                continue

        if '~hourly@' not in line and '~daily15minute@' not in line and '~weekly@' not in line:
            continue

        m = TREND_LINE_RE.match(line)
        if not m:
            continue
        metric = m.group('metric')
        icap_service_match = ICAP_SERVICE_BYTES_RE.match(metric)
        is_icap_service_bytes = bool(icap_service_match) and icap_service_match.group(1) != '_total_service_stats'
        if metric not in wanted_metrics and not is_icap_service_bytes:
            continue

        period = m.group('period')
        interval = int(m.group('interval'))
        values = [float(v) for v in m.group('values').split()]
        trend.setdefault(metric, {})[period] = (interval, values)

    if info['cert_cache_timeout'] is None:
        info['cert_cache_timeout'] = DEFAULT_CERT_CACHE_TIMEOUT

    t322 = tcp1_dns.get('322', 0)
    t323 = tcp1_dns.get('323', 0)
    t327 = tcp1_dns.get('327', 0)
    t343 = tcp1_dns.get('343', 0)
    t344 = tcp1_dns.get('344', 0)
    t345 = tcp1_dns.get('345', 0)
    good_responses = t322 + t323
    info['dns_bad_pct'] = round(t344 / good_responses * 100) if good_responses else None
    info['dns_server_failures'] = t327 + t343 + t345
    info['iface_errors'] = iface_errors_total

    trend['__reqmod_bytes__'] = sum_trend_metrics(
        trend, [f'icap:service:{name}:bytes_sent' for name in reqmod_services])
    trend['__respmod_bytes__'] = sum_trend_metrics(
        trend, [f'icap:service:{name}:bytes_sent' for name in respmod_services])

    for method_prefix, service_names in (('reqmod', reqmod_services), ('respmod', respmod_services)):
        for kind in ICAP_TXN_KINDS:
            total = sum(icap_txn_totals[kind].get(name, 0) for name in service_names)
            info[f'{method_prefix}_{kind}'] = round(total)

    ms_periods = trend.get(DNS_DWELL_MS_METRIC, {})
    count_periods = trend.get(DNS_DWELL_COUNT_METRIC, {})
    peak_dns_ms = None
    if 'daily15minute' in ms_periods and 'daily15minute' in count_periods:
        _, ms_values = ms_periods['daily15minute']
        _, count_values = count_periods['daily15minute']
        ratios = [ms / count for ms, count in zip(ms_values, count_values) if count]
        peak_dns_ms = round(max(ratios), 2) if ratios else None
    info['peak_dns_ms'] = peak_dns_ms

    return info, trend


def discover_paths(inputs, pattern):
    """Resolve a list of directories/files into a sorted, de-duplicated list of Paths.
    Directories are scanned for files matching pattern plus any .zip/.gz/.gzip archives."""
    paths = set()
    for raw in inputs:
        p = Path(raw)
        if p.is_dir():
            for glob_pattern in (pattern, '*.zip', '*.gz', '*.gzip'):
                paths.update(p.glob(glob_pattern))
        elif p.is_file():
            paths.add(p)
        else:
            sys.exit(f'Input not found: {raw}')
    return sorted(paths)


def iter_sysinfo_sources(paths):
    """Yield (display_name, open text-mode file object) for every SysInfo file found,
    transparently expanding .zip archives (which may hold multiple SysInfo files)
    and decompressing .gz/.gzip files."""
    for path in paths:
        suffix = path.suffix.lower()
        if suffix == '.zip':
            with zipfile.ZipFile(path) as zf:
                for name in zf.namelist():
                    if name.endswith('/'):
                        continue
                    with zf.open(name) as raw_fh:
                        yield f'{path.name}:{name}', io.TextIOWrapper(
                            raw_fh, encoding='utf-8', errors='replace')
        elif suffix in ('.gz', '.gzip'):
            with gzip.open(path, 'rt', errors='replace') as fh:
                yield path.name, fh
        else:
            with path.open('r', errors='replace') as fh:
                yield path.name, fh


def compute_metric_stats(trend, metric_name, kind):
    periods = trend.get(metric_name, {})

    stats = {}
    all_converted = []
    for window, period_key in PERIODS.items():
        if period_key not in periods:
            stats[window] = None
            continue
        interval, raw_values = periods[period_key]
        converted = convert(raw_values, interval, kind)
        stats[window] = top_n_avg(converted)
        all_converted.extend(converted)

    stats['Max'] = max(all_converted) if all_converted else None
    return stats


def add_totals_row(ws, data_start_row, value_start_col, exclude_labels=None):
    """Append a bold 'Total' row summing every numeric column from value_start_col onward,
    skipping any column whose row-1 header text is in exclude_labels."""
    exclude_labels = exclude_labels or set()
    total_row_num = ws.max_row + 1
    total_row = [''] * ws.max_column
    total_row[0] = 'Total'
    header_row = ws[1]
    for col_idx in range(value_start_col, ws.max_column + 1):
        if header_row[col_idx - 1].value in exclude_labels:
            continue
        numeric_vals = [
            r[col_idx - 1].value for r in ws.iter_rows(min_row=data_start_row, max_row=total_row_num - 1)
            if isinstance(r[col_idx - 1].value, (int, float))
        ]
        total_row[col_idx - 1] = round(sum(numeric_vals)) if numeric_vals else 'N/A'
    ws.append(total_row)
    bold_font = Font(bold=True)
    for cell in ws[total_row_num]:
        cell.font = bold_font
    return total_row_num


def build_report(inputs, output_path, pattern):
    paths = discover_paths(inputs, pattern)
    if not paths:
        sys.exit(f'No files matching "{pattern}" (or .zip/.gz/.gzip archives) found in: '
                  f'{", ".join(inputs)}')

    wb = Workbook()
    ws = wb.active
    ws.title = 'ProxySG Health Check'

    fixed_headers = ['Hostname', 'Serial Number', 'Appliance Identifier', 'SGOS Version', 'Model',
                      'CPU Core Count', 'RAM (GB)']
    secondary_fixed_headers = [h for h in fixed_headers if h not in ('SGOS Version', 'Model')]
    header_row1 = list(fixed_headers)
    header_row2 = [''] * len(fixed_headers)
    for label, _, kind in METRICS:
        unit = UNIT_SUFFIX[kind]
        header_row1 += [f'{label} ({unit})'] * len(PERIODS) + [f'{label} ({unit})']
        header_row2 += list(PERIODS.keys()) + ['Max']

    ws.append(header_row1)
    ws.append(header_row2)
    apply_header_comments(ws, (1, 2))

    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='1F4E78')
    for row in (1, 2):
        for cell in ws[row]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    cols_per_metric = len(PERIODS) + 1  # hour/day/week + max
    section_bounds = [(1, len(fixed_headers))]
    col = len(fixed_headers) + 1
    for _ in METRICS:
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + cols_per_metric - 1)
        section_bounds.append((col, col + cols_per_metric - 1))
        col += cols_per_metric
    for c in range(1, len(fixed_headers) + 1):
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)

    ws.freeze_panes = f'{get_column_letter(len(fixed_headers) + 1)}3'

    records = []
    for display_name, fh in iter_sysinfo_sources(paths):
        print(f'Parsing {display_name} ...')
        info, trend = parse_sysinfo(fh)
        if not info['serial']:
            print(f'  Skipping {display_name}: no serial number found (invalid SysInfo file)')
            continue
        records.append((info, trend))

    if not records:
        sys.exit('No valid SysInfo files found (all inputs were missing a serial number).')

    records.sort(key=lambda r: r[0]['hostname'].lower())

    for info, trend in records:
        row = [info['hostname'], info['serial'], info['identifier'], info['version'], info['model'],
               info['cpu_cores'], info['ram_gb']]
        for _, metric_name, kind in METRICS:
            stats = compute_metric_stats(trend, metric_name, kind)
            for window in list(PERIODS.keys()) + ['Max']:
                val = stats[window]
                row.append(round(val) if val is not None else 'N/A')
        ws.append(row)

    no_total_labels = {'CPU Utilization', 'Memory Utilization'}
    metric_col_label = {
        col: label
        for (start_col, end_col), (label, _, _) in zip(section_bounds[1:], METRICS)
        for col in range(start_col, end_col + 1)
    }

    total_row_num = ws.max_row + 1
    total_row = [''] * ws.max_column
    total_row[0] = 'Total'
    first_metric_col = len(fixed_headers) + 1  # column H
    for col_idx in range(first_metric_col, ws.max_column + 1):
        if metric_col_label.get(col_idx) in no_total_labels:
            continue
        numeric_vals = [
            r[col_idx - 1].value for r in ws.iter_rows(min_row=3, max_row=total_row_num - 1)
            if isinstance(r[col_idx - 1].value, (int, float))
        ]
        total_row[col_idx - 1] = round(sum(numeric_vals)) if numeric_vals else 'N/A'
    ws.append(total_row)

    bold_font = Font(bold=True)
    for cell in ws[total_row_num]:
        cell.font = bold_font

    center = Alignment(horizontal='center', vertical='center')
    for row_idx in range(3, total_row_num + 1):
        for col_idx in range(6, ws.max_column + 1):
            ws.cell(row=row_idx, column=col_idx).alignment = center

    thin = Side(style='thin', color='000000')
    thick = Side(style='thick', color='000000')

    def apply_border(cell, **sides):
        b = cell.border
        cell.border = Border(
            left=sides.get('left', b.left),
            right=sides.get('right', b.right),
            top=sides.get('top', b.top),
            bottom=sides.get('bottom', b.bottom),
        )

    for row_idx in range(1, total_row_num + 1):
        for col_idx in range(1, ws.max_column + 1):
            apply_border(ws.cell(row=row_idx, column=col_idx),
                         left=thin, right=thin, top=thin, bottom=thin)

    for start_col, end_col in section_bounds:
        for row_idx in range(1, total_row_num + 1):
            apply_border(ws.cell(row=row_idx, column=start_col), left=thick)
            apply_border(ws.cell(row=row_idx, column=end_col), right=thick)

    ws.column_dimensions['A'].width = 24
    for col_idx in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 14

    ws2 = wb.create_sheet('Diagnostics')
    diag_headers = secondary_fixed_headers + DIAGNOSTIC_HEADERS
    ws2.append(diag_headers)
    apply_header_comments(ws2, (1,))
    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for info, _ in records:
        ws2.append([
            info['hostname'], info['serial'], info['identifier'],
            info['cpu_cores'], info['ram_gb'],
            info['max_workers'], info['current_workers'], info['active_high_water'],
            info['iface_errors'],
            info['full_conn_queue'], info['cert_cache_timeout'],
            'Y' if info['delete_on_abandon'] else 'N',
            info['dns_bad_pct'] if info['dns_bad_pct'] is not None else 'N/A',
            info['dns_server_failures'],
            info['peak_dns_ms'] if info['peak_dns_ms'] is not None else 'N/A',
        ])

    diag_total_row_num = add_totals_row(
        ws2, 2, len(secondary_fixed_headers) + 1,
        exclude_labels={'Delete on Abandonment', 'DNS % of Bad Name Responses', 'Peak DNS Response Time (ms)', 'Cert Cache Timeout'})

    for row_idx in range(1, diag_total_row_num + 1):
        for col_idx in range(1, ws2.max_column + 1):
            apply_border(ws2.cell(row=row_idx, column=col_idx),
                         left=thin, right=thin, top=thin, bottom=thin)

    for row_idx in range(2, diag_total_row_num + 1):
        for col_idx in range(len(secondary_fixed_headers) - 1, ws2.max_column + 1):
            ws2.cell(row=row_idx, column=col_idx).alignment = center

    ws2.column_dimensions['A'].width = 24
    for col_idx in range(2, ws2.max_column + 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = 16
    ws2.freeze_panes = f'{get_column_letter(len(secondary_fixed_headers) + 1)}2'

    ws3 = wb.create_sheet('ICAP')
    icap_header_row1 = list(secondary_fixed_headers)
    icap_header_row2 = [''] * len(secondary_fixed_headers)
    icap_section_bounds = [(1, len(secondary_fixed_headers))]
    col = len(secondary_fixed_headers) + 1
    for method in ('REQMOD', 'RESPMOD'):
        label, metric_name, kind = next(m for m in ICAP_METRICS if m[0].startswith(method))
        unit = UNIT_SUFFIX[kind]
        icap_header_row1 += [f'{label} ({unit})'] * cols_per_metric
        icap_header_row2 += list(PERIODS.keys()) + ['Max']
        icap_section_bounds.append((col, col + cols_per_metric - 1))
        col += cols_per_metric

        txn_cols = ICAP_TXN_COLUMNS[method]
        icap_header_row1 += [f'{method} Transactions (Monthly Total)'] * len(txn_cols)
        icap_header_row2 += [short_label for short_label, _ in txn_cols]
        icap_section_bounds.append((col, col + len(txn_cols) - 1))
        col += len(txn_cols)

    ws3.append(icap_header_row1)
    ws3.append(icap_header_row2)
    apply_header_comments(ws3, (1, 2))
    for row in (1, 2):
        for cell in ws3[row]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    col = len(secondary_fixed_headers) + 1
    for method in ('REQMOD', 'RESPMOD'):
        ws3.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + cols_per_metric - 1)
        col += cols_per_metric
        n = len(ICAP_TXN_COLUMNS[method])
        ws3.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n - 1)
        col += n
    for c in range(1, len(secondary_fixed_headers) + 1):
        ws3.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)

    ws3.freeze_panes = f'{get_column_letter(len(secondary_fixed_headers) + 1)}3'

    for info, trend in records:
        row = [info['hostname'], info['serial'], info['identifier'],
               info['cpu_cores'], info['ram_gb']]
        for method, metric_key in (('REQMOD', '__reqmod_bytes__'), ('RESPMOD', '__respmod_bytes__')):
            stats = compute_metric_stats(trend, metric_key, 'bytes')
            for window in list(PERIODS.keys()) + ['Max']:
                val = stats[window]
                row.append(round(val) if val is not None else 'N/A')
            for _, info_key in ICAP_TXN_COLUMNS[method]:
                row.append(info[info_key])
        ws3.append(row)

    icap_total_row_num = add_totals_row(ws3, 3, len(secondary_fixed_headers) + 1)

    for row_idx in range(1, icap_total_row_num + 1):
        for col_idx in range(1, ws3.max_column + 1):
            apply_border(ws3.cell(row=row_idx, column=col_idx),
                         left=thin, right=thin, top=thin, bottom=thin)

    for start_col, end_col in icap_section_bounds:
        for row_idx in range(1, icap_total_row_num + 1):
            apply_border(ws3.cell(row=row_idx, column=start_col), left=thick)
            apply_border(ws3.cell(row=row_idx, column=end_col), right=thick)

    for row_idx in range(3, icap_total_row_num + 1):
        for col_idx in range(len(secondary_fixed_headers) - 1, ws3.max_column + 1):
            ws3.cell(row=row_idx, column=col_idx).alignment = center

    ws3.column_dimensions['A'].width = 24
    for col_idx in range(2, ws3.max_column + 1):
        ws3.column_dimensions[get_column_letter(col_idx)].width = 16

    thousands_format = '#,##0'
    decimal_format = '#,##0.00'
    peak_dns_col = diag_headers.index('Peak DNS Response Time (ms)') + 1
    for sheet, exempt_col in ((ws, None), (ws2, peak_dns_col), (ws3, None)):
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = decimal_format if cell.column == exempt_col else thousands_format

    wb.save(output_path)
    print(f'Report written to {output_path}')


def main():
    parser = argparse.ArgumentParser(
        description='Summarize ProxySG SysInfo usage/throughput into an Excel report.')
    parser.add_argument('inputs', nargs='*', default=[str(SCRIPT_DIR)],
                         help='Directories and/or .txt/.zip/.gz/.gzip files to scan '
                              '(default: script directory)')
    parser.add_argument('--output', '-o', default=str(SCRIPT_DIR / 'ProxySG_Health_Check_Report.xlsx'),
                         help='Output .xlsx path')
    parser.add_argument('--pattern', default='*.txt',
                         help='Glob pattern for plain-text SysInfo files when scanning a directory '
                              '(default: *.txt)')
    args = parser.parse_args()
    build_report(args.inputs, args.output, args.pattern)


if __name__ == '__main__':
    main()
