from flask import Flask, render_template, request, jsonify, send_file
from bs4 import BeautifulSoup
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

import requests
import re
import threading
import uuid
import os
import sqlite3
import time
import math
import logging
from functools import wraps
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
from contextlib import closing

from urllib.parse import urljoin, urlsplit
from html import unescape


app = Flask(__name__)
app.logger.setLevel(logging.INFO)
BUILD_VERSION = "2026-12-05-unification-word-2"
app.logger.info("JRI BUILD %s", BUILD_VERSION)

BASE = 'https://ara.jri.ac.ir'
LIST = BASE + '/Judge/Index'

JOBS = {}
ANALYSIS_JOBS = {}

SOURCE_ID = 'national_judgments'
SOURCE_NAME = 'سامانه ملی آرای قضایی پژوهشگاه قوه قضاییه'

PAGE_SIZE = 25

QAVANIN_BASE = 'https://nezamat.ir'
QAVANIN_LIST = QAVANIN_BASE + '/'
QAVANIN_SOURCE_ID = 'national_laws'
QAVANIN_SOURCE_NAME = 'نظامات؛ مجموعه تنقیحی قوانین و مقررات'
QAVANIN_PAGE_SIZE = 10

UNIFICATION_SOURCE_ID = 'unification_decisions'
UNIFICATION_SOURCE_NAME = 'بانک آرای وحدت رویه دیوان عالی کشور؛ متن بازبینی‌شده از PDFهای اصلی'
UNIFICATION_DB_PATH = os.environ.get(
    'UNIFICATION_DB_PATH',
    os.path.join(os.path.dirname(os.path.abspath(__file__)), 'unification_final.sqlite')
)


# =========================================================
# NORMALIZE TEXT
# =========================================================

def norm(s):
    if not s:
        return ''

    s = str(s)

    s = (
        s.replace('ي', 'ی')
         .replace('ك', 'ک')
         .replace('\u200c', ' ')
    )

    return re.sub(r'\s+', ' ', s).strip()


def fa_to_en(s):
    if s is None:
        return ''

    return str(s).translate(
        str.maketrans(
            '۰۱۲۳۴۵۶۷۸۹',
            '0123456789'
        )
    )


# =========================================================
# QUERY
# =========================================================

def parse_query(q):

    parts = re.split(
        r'\s+(AND|NOT)\s+',
        q.strip(),
        flags=re.I
    )

    include = []
    exclude = []

    mode = 'AND'

    for part in parts:

        if part.upper() in ('AND', 'NOT'):
            mode = part.upper()
            continue

        part = part.strip().strip('"“”')

        if not part:
            continue

        if mode == 'NOT':
            exclude.append(part)
        else:
            include.append(part)

        mode = 'AND'

    return include, exclude


def matches(text, query):

    text = norm(text)

    include, exclude = parse_query(query)

    if not include:
        return False

    for item in include:
        if norm(item) not in text:
            return False

    for item in exclude:
        if norm(item) in text:
            return False

    return True



_JUDICIAL_DIGITS = str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩', '01234567890123456789')

def legal_query_matches(text, query):
    """Match whole, adjacent words within one selected judgment field."""
    field = norm(text).translate(_JUDICIAL_DIGITS)
    include, exclude = parse_query(query)

    def present(clause):
        phrase = norm(clause).translate(_JUDICIAL_DIGITS)
        return bool(phrase and re.search(
            r'(?<!\w)' + re.escape(phrase) + r'(?!\w)', field
        ))

    return (bool(include) and all(map(present, include))
            and not any(map(present, exclude)))

# =========================================================
# HTTP SESSION
# =========================================================

def make_session():

    session = requests.Session()

    session.headers.update({
        'User-Agent':
            'Mozilla/5.0 (Linux; Android 13) '
            'AppleWebKit/537.36 '
            '(KHTML, like Gecko) '
            'Chrome/120.0 Mobile Safari/537.36',

        'Accept':
            'text/html,application/xhtml+xml,'
            'application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',

        'Accept-Language':
            'fa-IR,fa;q=0.9,en-US;q=0.7,en;q=0.6',

        'Referer': LIST
    })

    return session


# =========================================================
# RESULT LINKS
# =========================================================

def get_vote_links(html):

    soup = BeautifulSoup(
        html,
        'html.parser'
    )

    links = []
    seen = set()

    for a in soup.find_all(
        'a',
        href=True
    ):

        href = a.get(
            'href',
            ''
        )

        if '/Judge/Text/' not in href:
            continue

        url = urljoin(
            BASE,
            href.split('?')[0]
        )

        if url not in seen:

            seen.add(url)
            links.append(url)

    return links


# =========================================================
# TOTAL RESULTS / TOTAL PAGES
# =========================================================

def extract_total_results(html):

    soup = BeautifulSoup(
        html,
        'html.parser'
    )

    text = norm(
        soup.get_text(
            ' ',
            strip=True
        )
    )

    patterns = [
        r'تعداد\s*یافته\s*ها\s*[:：]?\s*([0-9۰-۹,٬]+)',
        r'تعداد\s*یافته‌ها\s*[:：]?\s*([0-9۰-۹,٬]+)',
        r'تعداد\s*یافته\s*[:：]?\s*([0-9۰-۹,٬]+)'
    ]

    for pattern in patterns:

        m = re.search(
            pattern,
            text
        )

        if not m:
            continue

        value = fa_to_en(
            m.group(1)
        )

        value = (
            value
            .replace(',', '')
            .replace('٬', '')
        )

        try:
            return int(value)
        except ValueError:
            pass

    return None


def extract_page_numbers(html):

    soup = BeautifulSoup(
        html,
        'html.parser'
    )

    select = soup.find(
        'select',
        attrs={
            'name': 'PageNumbers'
        }
    )

    if not select:
        return []

    pages = []

    for option in select.find_all(
        'option'
    ):

        value = fa_to_en(
            option.get(
                'value',
                ''
            )
        ).strip()

        if value.isdigit():
            pages.append(
                int(value)
            )

    return pages


def extract_total_pages(html):

    pages = extract_page_numbers(
        html
    )

    if pages:
        return max(pages)

    total_results = extract_total_results(
        html
    )

    if total_results is not None:

        return max(
            1,
            math.ceil(
                total_results / PAGE_SIZE
            )
        )

    links = get_vote_links(
        html
    )

    if links:
        return 1

    return 0


# =========================================================
# FORM HELPERS
# =========================================================

def hidden_fields(form):

    data = []

    if not form:
        return data

    for inp in form.find_all(
        'input'
    ):

        name = inp.get(
            'name'
        )

        if not name:
            continue

        input_type = (
            inp.get(
                'type',
                ''
            )
            .lower()
        )

        if input_type != 'hidden':
            continue

        value = inp.get(
            'value',
            ''
        )

        data.append(
            (name, value)
        )

    return data


def find_search_form(html):

    soup = BeautifulSoup(
        html,
        'html.parser'
    )

    form = soup.find(
        'form',
        id='frmSearch'
    )

    if form:
        return form

    for f in soup.find_all(
        'form'
    ):

        if f.find(
            attrs={'name': 'Title'}
        ):
            return f

    return None


def find_pagination_form(html):

    soup = BeautifulSoup(
        html,
        'html.parser'
    )

    for form in soup.find_all(
        'form'
    ):

        if form.find(
            attrs={'name': 'PageNumbers'}
        ):
            return form

    return None


# =========================================================
# JUDICIAL HTTP RETRY / BACKOFF
# =========================================================

from email.utils import parsedate_to_datetime

_jri_lock = threading.Lock()
_jri_next = 0.0

_jri_cool_until = 0.0
_jri_reason = ''
_JRI_SPACING = 3

def _jri_delay(header, attempt):
    value = (header or '').strip()
    if value.isascii() and value.isdigit():
        return int(value), 'زمان اعلام‌شدهٔ پژوهشگاه'
    try:
        date = parsedate_to_datetime(value)
        if date.tzinfo is not None:
            return max(0, date.timestamp() - time.time()), 'زمان اعلام‌شدهٔ پژوهشگاه'
    except (TypeError, ValueError, OverflowError, AttributeError, OSError):
        pass
    return min(300, _JRI_SPACING * 2 ** (attempt - 1)), 'مکث برنامه؛ پژوهشگاه زمان معتبری اعلام نکرده است'

def _jri_pause(seconds, job):
    deadline = time.monotonic() + seconds
    while True:
        if job is not None and job.get('cancel'):
            raise InterruptedError('جست‌وجو لغو شد.')
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return
        time.sleep(min(remaining, 1))


def _jri_encoding(response):
    # Prefer explicit charset; avoid statistical detection for valid UTF-8.
    content_type = response.headers.get('Content-Type', '')
    charset = re.search(r'charset\s*=\s*["\']?([^;\s"\']+)', content_type, re.I)
    if charset:
        try:
            response.content.decode(charset.group(1), errors='strict')
            return charset.group(1)
        except (LookupError, UnicodeError):
            pass
    try:
        response.content.decode('utf-8', errors='strict')
        return 'utf-8'
    except UnicodeError:
        return response.apparent_encoding or 'utf-8'


def _jri_slot(job):
    global _jri_next
    started = time.monotonic()
    while True:
        if job is not None and job.get('cancel'):
            raise InterruptedError('جست‌وجو لغو شد.')
        with _jri_lock:
            now = time.monotonic()
            wait = max(_jri_next, _jri_cool_until) - now
            reason = _jri_reason if _jri_cool_until > now else None
            if wait <= 0:
                _jri_next = now + _JRI_SPACING
                waited = time.monotonic() - started
                if waited >= 0.1:
                    app.logger.info("JRI WAIT seconds=%.3f", waited)
                return
        if job is not None and reason:
            job['message'] = f'{reason}؛ {math.ceil(wait)} ثانیه تا تلاش بعدی.'
        time.sleep(min(wait, 1))

# One process-wide limit, including searches from other tabs.
_jri_capacity = threading.Condition()
_jri_active = 0
_jri_parallel_limit = 2


def _jri_bounded_request(func):
    @wraps(func)
    def bounded(*args, **kwargs):
        global _jri_active
        job = kwargs.get('job')
        with _jri_capacity:
            while _jri_active >= _jri_parallel_limit:
                if job is not None and job.get('cancel'):
                    raise InterruptedError('جست‌وجو لغو شد.')
                _jri_capacity.wait(timeout=0.25)
            if job is not None and job.get('cancel'):
                raise InterruptedError('جست‌وجو لغو شد.')
            _jri_active += 1
        try:
            return func(*args, **kwargs)
        finally:
            with _jri_capacity:
                _jri_active -= 1
                _jri_capacity.notify_all()
    return bounded


def _jri_reduce_parallelism():
    global _jri_parallel_limit
    with _jri_capacity:
        if _jri_parallel_limit != 1:
            _jri_parallel_limit = 1
            app.logger.warning("JRI CONCURRENCY limit=1 reason=HTTP429")
        _jri_capacity.notify_all()


@_jri_bounded_request
def judicial_request_with_retry(
    session,
    method,
    url,
    *,
    data=None,
    timeout=45,
    attempts=4,
    job=None,
    context='ارتباط با سامانه رسمی'
):
    """Request ara.jri.ac.ir with bounded retry/backoff.

    Temporary timeouts/5xx/429 errors are retried instead of aborting the
    entire judicial search. Existing collected results stay in JOBS.
    """
    global _jri_cool_until, _jri_reason
    last_error = None
    retry_statuses = {408, 425, 429, 500, 502, 503, 504}

    attempt = 1
    rate_hits = 0
    request_id = uuid.uuid4().hex[:10]
    safe_path = urlsplit(url).path
    while True:
        try:
            _jri_slot(job)
            if job is not None:
                job['message'] = f'{context}؛ درخواست ارسال شد، در انتظار پاسخ سامانه.'
            started = time.monotonic()
            app.logger.info(
                "JRI REQUEST id=%s method=%s path=%s attempt=%s rate_hits=%s timeout=%s",
                request_id, method, safe_path, attempt, rate_hits, timeout)
            response = session.request(
                method,
                url,
                data=data,
                timeout=timeout,
                allow_redirects=True
            )

            app.logger.info(
                "JRI RESPONSE id=%s status=%s seconds=%.3f bytes=%s",
                request_id, response.status_code, time.monotonic() - started,
                len(response.content))
            if response.status_code == 429:
                _jri_reduce_parallelism()
                rate_hits += 1
                delay, reason = _jri_delay(response.headers.get('Retry-After'), rate_hits)
                with _jri_lock:
                    deadline = time.monotonic() + delay
                    if deadline >= _jri_cool_until:
                        _jri_cool_until, _jri_reason = deadline, reason
                app.logger.warning(
                    "JRI RATE_LIMIT id=%s wait_seconds=%.3f source=%s hit=%s",
                    request_id, delay, reason, rate_hits)
                response.close()
                if rate_hits >= 7:
                    raise RuntimeError(f'محدودیت تعداد درخواست‌های سامانه رسمی (HTTP 429) پس از هفت پاسخ محدودیت ادامه داشت.')
                continue

            if response.status_code in retry_statuses:
                raise requests.exceptions.HTTPError(
                    f'temporary HTTP {response.status_code}',
                    response=response
                )

            response.raise_for_status()
            decode_started = time.monotonic()
            response.encoding = _jri_encoding(response)
            app.logger.info("JRI DECODE id=%s encoding=%s seconds=%.3f",
                            request_id, response.encoding,
                            time.monotonic() - decode_started)
            return response

        except (
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError,
            requests.exceptions.HTTPError,
        ) as exc:
            last_error = exc
            app.logger.warning(
                "JRI ERROR id=%s type=%s seconds=%.3f",
                request_id, type(exc).__name__, time.monotonic() - started)
            status = getattr(getattr(exc, 'response', None), 'status_code', None)

            # Permanent ordinary 4xx errors should not be retried.
            if status is not None and 400 <= status < 500 and status not in retry_statuses:
                raise

            if attempt >= attempts:
                break

            if job is not None:
                job['message'] = (
                    f'{context} پاسخ نداد؛ تلاش مجدد {attempt + 1} از {attempts}...'
                )

            # Exponential but bounded pause: 2, 4, 8 seconds.
            pause = min(8.0, 2.0 * (2 ** (attempt - 1)))
            app.logger.info("JRI RETRY id=%s wait_seconds=%.3f", request_id, pause)
            _jri_pause(pause, job)
            attempt += 1

    raise last_error or RuntimeError('ارتباط با سامانه رسمی برقرار نشد.')


# =========================================================
# INITIAL OFFICIAL SEARCH
# =========================================================

def official_search(
    session,
    query,
    search_title,
    search_abstract,
    search_text,
    *, job=None
):

    initial = judicial_request_with_retry(
        session,
        'GET',
        LIST,
        timeout=45,
        attempts=4,
        job=job,
        context='دریافت صفحه جست‌وجوی سامانه رسمی'
    )

    form = find_search_form(
        initial.text
    )

    payload = hidden_fields(
        form
    )

    controlled = {
        'Title',
        'IsTitleSearch',
        'IsAbstractSearch',
        'IsTextSearch',
        '_IsOfficial',
        '_IsCivil',
        '_IsPenal',
        'SeachTextType',
        'SortColumn',
        'SortDesc'
    }

    payload = [
        (k, v)
        for k, v in payload
        if k not in controlled
    ]

    payload.append(
        ('Title', query)
    )

    if search_title:
        payload.append(
            ('IsTitleSearch', 'true')
        )

    payload.append(
        ('IsTitleSearch', 'false')
    )

    if search_abstract:
        payload.append(
            ('IsAbstractSearch', 'true')
        )

    payload.append(
        ('IsAbstractSearch', 'false')
    )

    if search_text:
        payload.append(
            ('IsTextSearch', 'true')
        )

    payload.append(
        ('IsTextSearch', 'false')
    )

    payload.append(
        ('_IsOfficial', 'false')
    )

    payload.append(
        ('_IsCivil', 'false')
    )

    payload.append(
        ('_IsPenal', 'false')
    )

    payload.append(
        ('SeachTextType', '1')
    )

    payload.append(
        ('SortColumn', 'Overdate')
    )

    payload.append(
        ('SortDesc', 'True')
    )

    response = judicial_request_with_retry(
        session,
        'POST',
        LIST,
        data=payload,
        timeout=45,
        attempts=4,
        job=job,
        context='اجرای جست‌وجوی سامانه رسمی'
    )

    return response.text


# =========================================================
# PAGINATION
# =========================================================

def get_page(
    session,
    previous_html,
    page,
    job=None
):

    form = find_pagination_form(
        previous_html
    )

    payload = hidden_fields(
        form
    )

    controlled = {
        'PageNumbers',
        'PageNumber',
        'PageSize'
    }

    payload = [
        (k, v)
        for k, v in payload
        if k not in controlled
    ]

    payload.append(
        ('PageNumbers', str(page))
    )

    payload.append(
        ('PageNumber', str(page))
    )

    payload.append(
        ('PageSize', str(PAGE_SIZE))
    )

    response = judicial_request_with_retry(
        session,
        'POST',
        LIST,
        data=payload,
        timeout=45,
        attempts=4,
        job=job,
        context=f'دریافت صفحه {page} از سامانه رسمی'
    )

    return response.text


# =========================================================
# EXTRACT SECTIONS FROM EACH JUDGMENT
# =========================================================

def extract_between(
    text,
    starts,
    ends
):

    text = norm(text)

    start_position = None

    for marker in starts:

        p = text.find(marker)

        if p != -1:

            p += len(marker)

            if (
                start_position is None
                or p < start_position
            ):
                start_position = p

    if start_position is None:
        return ''

    end_position = len(text)

    for marker in ends:

        p = text.find(
            marker,
            start_position
        )

        if (
            p != -1
            and p < end_position
        ):
            end_position = p

    return norm(
        text[
            start_position:
            end_position
        ]
    )


def fetch_vote(url, session, *, job=None):

    vote_started = time.monotonic()

    response = judicial_request_with_retry(
        session, 'GET', url, timeout=30, job=job,
        context='دریافت متن رأی'
    )
    parse_started = time.monotonic()

    soup = BeautifulSoup(
        response.text,
        'html.parser'
    )

    # نسخه خام متن قابل مشاهده صفحه رسمی؛ برای بخش «متن کامل آرا»
    # این مقدار هرگز به مدل سپرده نمی‌شود و مدل اجازه بازنویسی آن را ندارد.
    raw_official_text = soup.get_text(
        '\n',
        strip=False
    )

    full_text = norm(
        soup.get_text(
            ' ',
            strip=True
        )
    )

    title = extract_between(
        full_text,
        ['عنوان: ', 'عنوان : ', 'عنوان'],
        [
            'پیام:',
            'پیام :',
            'پیام',
            'مستندات'
        ]
    )

    if not title:

        h = (
            soup.find('h1')
            or soup.find('h2')
        )

        if h:

            title = norm(
                h.get_text(
                    ' ',
                    strip=True
                )
            )

    if not title:

        title = 'رأی قضایی'

    abstract = extract_between(
        full_text,
        [
            'پیام: ',
            'پیام : ',
            'پیام'
        ],
        [
            'مستندات',
            'شماره دادنامه قطعی',
            'گروه رأی',
            'آراء منتخب پرونده'
        ]
    )

    body_markers = [
        'رأی شعبه بدوی',
        'رای شعبه بدوی',
        'رأی دادگاه بدوی',
        'رای دادگاه بدوی',
        'رأی دادگاه تجدیدنظر',
        'رای دادگاه تجدیدنظر',
        'رأی شعبه تجدیدنظر',
        'رای شعبه تجدیدنظر',
        'رأی شعبه دیوان عالی کشور',
        'رای شعبه دیوان عالی کشور'
    ]

    starts = []

    for marker in body_markers:

        p = full_text.find(
            marker
        )

        if p != -1:
            starts.append(p)

    if starts:

        body = full_text[
            min(starts):
        ]

    else:

        body = full_text

    footer_position = len(body)

    for marker in [
        'نقد رأی',
        'نقد رای',
        'تعدادموافق',
        'تماس با ما'
    ]:

        p = body.find(
            marker
        )

        if (
            p != -1
            and p < footer_position
        ):
            footer_position = p

    body = norm(
        body[:footer_position]
    )

    app.logger.info(
        "JRI VOTE path=%s parse_seconds=%.3f total_seconds=%.3f chars=%s",
        urlsplit(url).path, time.monotonic() - parse_started,
        time.monotonic() - vote_started, len(body))
    return {
        'url': url,
        'title': title,
        'abstract': abstract,
        'body': body,
        'text': full_text,
        'raw_official_text': raw_official_text,
        'source': SOURCE_NAME
    }


# =========================================================
# MATCH
# =========================================================

def vote_matches(
    vote,
    query,
    search_title,
    search_abstract,
    search_text
):

    selected = []

    if search_title:

        selected.append(
            vote.get(
                'title',
                ''
            )
        )

    if search_abstract:

        selected.append(
            vote.get(
                'abstract',
                ''
            )
        )

    if search_text:

        selected.append(
            vote.get(
                'body',
                ''
            )
        )

    return matches(
        ' '.join(selected),
        query
    )


def matched_in(
    vote,
    query,
    search_title,
    search_abstract,
    search_text
):

    locations = []

    if (
        search_title
        and matches(
            vote.get('title', ''),
            query
        )
    ):
        locations.append(
            'عنوان'
        )

    if (
        search_abstract
        and matches(
            vote.get('abstract', ''),
            query
        )
    ):
        locations.append(
            'پیام'
        )

    if (
        search_text
        and matches(
            vote.get('body', ''),
            query
        )
    ):
        locations.append(
            'متن رأی'
        )

    return locations


# =========================================================
# NEZAMAT.IR - LAWS AND REGULATIONS ENGINE
# The public route name /api/qavanin/search is kept unchanged so
# the existing index.html continues to work without modification.
# =========================================================

def make_qavanin_session():
    session = requests.Session()
    session.headers.update({
        'User-Agent': (
            'Mozilla/5.0 (Linux; Android 14) '
            'AppleWebKit/537.36 (KHTML, like Gecko) '
            'Chrome/153.0.0.0 Mobile Safari/537.36'
        ),
        'Accept': (
            'text/html,application/xhtml+xml,application/xml;q=0.9,'
            'image/avif,image/webp,*/*;q=0.8'
        ),
        'Accept-Language': 'fa-IR,fa;q=0.9,en-US;q=0.7,en;q=0.6',
        'Referer': QAVANIN_LIST,
        'Connection': 'keep-alive'
    })
    return session




def qavanin_get_with_retry(session, url, *, params=None, timeout=35, attempts=7):
    """GET from Nezamat with bounded retry/backoff.

    A catalogue page is never silently skipped: after all retries fail, the
    exception is raised so the job is reported incomplete rather than done.
    """
    last_error = None
    retry_statuses = {408, 425, 429, 500, 502, 503, 504}
    for attempt in range(1, attempts + 1):
        try:
            response = session.get(
                url, params=params, timeout=timeout, allow_redirects=True
            )
            if response.status_code in retry_statuses:
                raise requests.exceptions.HTTPError(
                    f'temporary HTTP {response.status_code}', response=response
                )
            response.raise_for_status()
            return response
        except (
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError,
            requests.exceptions.HTTPError,
        ) as exc:
            last_error = exc
            # Do not retry ordinary permanent 4xx responses.
            status = getattr(getattr(exc, 'response', None), 'status_code', None)
            if status is not None and 400 <= status < 500 and status not in retry_statuses:
                raise
            if attempt >= attempts:
                break
            # Re-open the TCP connection on the next attempt.
            try:
                session.close()
            except Exception:
                pass
            delay = min(8.0, 0.6 * (2 ** (attempt - 1)))
            time.sleep(delay)
    raise last_error or RuntimeError('ارتباط با نظامات برقرار نشد.')


def qavanin_is_challenge(html):
    # Kept for compatibility with the old engine. Nezamat does not use
    # the ArvanCloud challenge that blocked qavanin.ir from Render.
    lower = (html or '').lower()
    return (
        'transferring to the website' in lower
        and 'arvancloud' in lower
    )


def qavanin_search_page(
    session,
    query,
    page=1,
    search_title=True,
    search_text=False
):
    """Fetch a Nezamat HTML search-results page (fallback path)."""
    params = {
        's': query,
        'post_type': 'post'
    }

    url = QAVANIN_LIST if page <= 1 else urljoin(
        QAVANIN_BASE,
        f'/page/{int(page)}/'
    )

    response = session.get(
        url,
        params=params,
        timeout=35,
        allow_redirects=True
    )
    response.raise_for_status()
    response.encoding = response.apparent_encoding or 'utf-8'

    if qavanin_is_challenge(response.text):
        raise RuntimeError('منبع قوانین صفحه امنیتی غیرقابل پردازش برگرداند.')

    return response.text


def qavanin_rest_page(session, query=None, page=1, per_page=100):
    """Enumerate Nezamat's real laws/posts collection page by page.

    Diagnostic data from Nezamat confirms that the legal corpus is the
    WordPress ``post`` collection (rest_base=posts) with about 41.9k records.
    The user's query is intentionally NOT sent to WordPress; matching is done
    locally so remote search ranking/candidate limits cannot truncate results.
    """
    url = urljoin(QAVANIN_BASE, '/wp-json/wp/v2/posts')
    params = {
        'page': max(1, int(page)),
        'per_page': min(max(int(per_page), 1), 100),
        'status': 'publish',
        'orderby': 'date',
        'order': 'desc',
        '_fields': 'id,title,link'
    }
    response = qavanin_get_with_retry(
        session, url, params=params, timeout=35, attempts=7
    )
    data = response.json()

    items = []
    seen = set()
    for row in data if isinstance(data, list) else []:
        href = (row.get('link') or '').strip()
        raw_title = row.get('title') or ''
        if isinstance(raw_title, dict):
            raw_title = raw_title.get('rendered', '')
        title = norm(
            BeautifulSoup(unescape(str(raw_title)), 'html.parser')
            .get_text(' ', strip=True)
        )
        if not href or not _same_nezamat_host(href):
            continue
        key = href.split('#', 1)[0].rstrip('/') + '/'
        if key in seen:
            continue
        seen.add(key)
        items.append({'url': key, 'title': title or 'قانون یا مقرره', 'subtype': 'post'})

    def _header_int(name):
        try:
            return int(response.headers.get(name, '') or 0)
        except (TypeError, ValueError):
            return 0

    return items, _header_int('X-WP-Total'), _header_int('X-WP-TotalPages')

def _same_nezamat_host(url):
    return bool(re.match(r'^https?://(?:www\.)?nezamat\.ir(?:/|$)', url, re.I))


def get_law_links(html):
    """Extract document links from a Nezamat results page."""
    soup = BeautifulSoup(html, 'html.parser')
    results = []
    seen = set()

    # Prefer links inside article/result containers when present.
    containers = soup.find_all(['article', 'main'])
    roots = containers if containers else [soup]

    for root in roots:
        for a in root.find_all('a', href=True):
            href = (a.get('href') or '').strip()
            title = norm(a.get_text(' ', strip=True))
            if not href or not title:
                continue

            url = urljoin(QAVANIN_BASE, href)
            if not _same_nezamat_host(url):
                continue

            low = url.lower()
            # Exclude listing, archive, category, tag, feed and utility links.
            if any(x in low for x in (
                '/page/', '/category/', '/tag/', '/author/', '/feed/',
                '/wp-', '?s=', '#comment', '/comments/'
            )):
                continue
            if url.rstrip('/') == QAVANIN_BASE.rstrip('/'):
                continue

            # Result titles are normally substantial. This also filters
            # menu labels such as خانه / تماس / بعدی.
            if len(title) < 8:
                continue

            key = url.split('#', 1)[0].rstrip('/')
            if key in seen:
                continue
            seen.add(key)
            results.append({'url': key + '/', 'title': title})

    return results


def extract_qavanin_total_results(html):
    soup = BeautifulSoup(html, 'html.parser')
    page_text = norm(soup.get_text(' ', strip=True))
    patterns = (
        r'([0-9۰-۹,٬]+)\s*نتیجه',
        r'تعداد\s*(?:نتایج|یافته[^ ]*)\s*[:：]?\s*([0-9۰-۹,٬]+)'
    )
    for pattern in patterns:
        m = re.search(pattern, page_text)
        if not m:
            continue
        value = fa_to_en(m.group(1)).replace(',', '').replace('٬', '')
        try:
            return int(value)
        except ValueError:
            pass
    return None


def _metadata_value(text, labels):
    for label in labels:
        m = re.search(
            re.escape(label) + r'\s*[:：]?\s*([^\n|]{1,120})',
            text,
            flags=re.I
        )
        if m:
            value = norm(m.group(1))
            # Stop at another common metadata label if the HTML collapsed
            # several fields onto one line.
            value = re.split(
                r'\s+(?:تصویب|انتشار|شماره|دسته)\s*[:：]',
                value,
                maxsplit=1
            )[0].strip()
            return value
    return ''


def fetch_law(url, session):
    response = qavanin_get_with_retry(
        session, url, timeout=35, attempts=5
    )
    response.encoding = response.apparent_encoding or 'utf-8'

    if qavanin_is_challenge(response.text):
        raise RuntimeError('صفحه سند توسط لایه امنیتی قابل دریافت نیست.')

    soup = BeautifulSoup(response.text, 'html.parser')
    for tag in soup(['script', 'style', 'noscript', 'svg', 'form']):
        tag.decompose()

    # Title: article h1 first, then document title.
    title = ''
    for selector in ('article h1', 'main h1', 'h1.entry-title', 'h1', 'h2.entry-title'):
        h = soup.select_one(selector)
        if h:
            candidate = norm(h.get_text(' ', strip=True))
            if candidate and candidate not in ('نظامات', 'جستجو'):
                title = candidate
                break
    if not title and soup.title:
        title = norm(soup.title.get_text(' ', strip=True)).split(' – ')[0]
    if not title:
        title = 'قانون یا مقرره'

    # Prefer the article/main body instead of the whole page, so menus and
    # sidebars do not pollute legal text or text-search matches.
    content = (
        soup.select_one('article .entry-content')
        or soup.select_one('main .entry-content')
        or soup.select_one('article')
        or soup.select_one('main')
        or soup.body
        or soup
    )
    body = norm(content.get_text(' ', strip=True))
    full_text = body

    # Remove a repeated heading at the start of the body.
    if title and body.startswith(title):
        body = norm(body[len(title):])

    # Trim obvious site footer material if it leaked into the content.
    footer_position = len(body)
    for marker in (
        'دیدگاهتان را بنویسید', 'ارسال دیدگاه', 'تمامی حقوق',
        '©', 'نظامات؛ مجموعه تنقیحی'
    ):
        pos = body.find(marker)
        if pos > 100 and pos < footer_position:
            footer_position = pos
    body = norm(body[:footer_position])

    meta_text = norm(soup.get_text(' ', strip=True))
    approval_date = _metadata_value(meta_text, ('تصویب', 'تاریخ تصویب'))
    publication_date = _metadata_value(meta_text, ('انتشار', 'تاریخ انتشار'))
    document_number = _metadata_value(meta_text, ('شماره',))
    category = _metadata_value(meta_text, ('دسته',))

    return {
        'url': response.url,
        'title': title,
        'abstract': '',
        'body': body,
        'text': full_text,
        'source': QAVANIN_SOURCE_NAME,
        'approval_date': approval_date,
        'publication_date': publication_date,
        'document_number': document_number,
        'category': category
    }


def _extract_named_section(text, start_markers, end_markers):
    raw = norm(text)
    starts = [(raw.find(m), m) for m in start_markers if raw.find(m) != -1]
    if not starts:
        return ''
    p, m = min(starts, key=lambda x: x[0])
    start = p + len(m)
    end = len(raw)
    for e in end_markers:
        ep = raw.find(e, start)
        if ep != -1 and ep < end:
            end = ep
    return norm(raw[start:end])


def enrich_law_sections(law):
    body = law.get('body', '') or ''
    law['main_text'] = _extract_named_section(
        body, ('متن مصوبه','متن قانون','متن مقرره','متن'),
        ('تحقیق','پژوهش','تحلیل','توضیحات','اطلاعات تنقیحی','سوابق تنقیحی',
         'تنقیح','تاریخچه','قوانین و مقررات مرتبط','مقررات مرتبط','اسناد مرتبط')
    )
    law['research_text'] = _extract_named_section(
        body, ('تحقیق','پژوهش','تحلیل','توضیحات'),
        ('اطلاعات تنقیحی','سوابق تنقیحی','تنقیح','تاریخچه',
         'قوانین و مقررات مرتبط','مقررات مرتبط','اسناد مرتبط')
    )
    law['consolidation_text'] = _extract_named_section(
        body, ('اطلاعات تنقیحی','سوابق تنقیحی','تنقیح','تاریخچه'),
        ('قوانین و مقررات مرتبط','مقررات مرتبط','اسناد مرتبط')
    )
    law['related_text'] = _extract_named_section(
        body, ('قوانین و مقررات مرتبط','مقررات مرتبط','اسناد مرتبط',
               'منابع مرتبط','پیوندهای مرتبط'), ()
    )
    return law


def law_matches(law, query, search_title, search_text):
    selected = []
    if search_title:
        selected.append(law.get('title', ''))
    if search_text:
        selected.extend([
            law.get('body', ''),
            law.get('main_text', ''),
            law.get('research_text', ''),
            law.get('consolidation_text', ''),
            law.get('related_text', '')
        ])
    return matches(' '.join(selected), query)


def law_matched_in(law, query, search_title, search_text):
    locations = []
    if search_title and matches(law.get('title', ''), query):
        locations.append('عنوان')
    if search_text:
        checks = [
            ('متن قانون/مقرره', law.get('main_text', '')),
            ('تحقیق/پژوهش/تحلیل', law.get('research_text', '')),
            ('اطلاعات تنقیحی/تاریخچه', law.get('consolidation_text', '')),
            ('قوانین و مقررات مرتبط', law.get('related_text', ''))
        ]
        hit = False
        for label, value in checks:
            if value and matches(value, query):
                locations.append(label)
                hit = True
        if not hit and matches(law.get('body', ''), query):
            locations.append('متن کامل سند')
    return locations


def qavanin_worker(jid, query, max_pages, search_title, search_text):
    job = JOBS[jid]
    session = make_qavanin_session()

    try:
        job['message'] = 'در حال پیمایش مجموعه کامل قوانین و مقررات نظامات...'

        # Enumerate the COMPLETE searchable index. The user query is matched
        # locally so Nezamat's 100-candidate remote-search cap cannot truncate
        # the universe of documents.
        first_items, catalog_total, catalog_pages = qavanin_rest_page(
            session, None, page=1, per_page=100
        )

        if not first_items:
            job['status'] = 'done'
            job['progress'] = 100
            job['total_pages'] = 0
            job['message'] = 'فهرست قابل جست‌وجوی نظامات خالی برگردانده شد.'
            return

        pages_to_scan = catalog_pages or max_pages
        job['site_total_pages'] = catalog_pages
        job['total_pages'] = pages_to_scan
        job['official_results'] = catalog_total

        seen = set()

        for page in range(1, pages_to_scan + 1):
            if job['cancel']:
                break

            job['current_page'] = page
            job['message'] = (
                f'در حال بررسی صفحه {page} از {pages_to_scan} فهرست کامل نظامات...'
            )

            if page == 1:
                items = first_items
            else:
                items, _, _ = qavanin_rest_page(
                    session, None, page=page, per_page=100
                )

            if not items:
                break

            new_on_page = 0
            for item in items:
                if job['cancel']:
                    break

                url = item['url']
                if url in seen:
                    continue
                seen.add(url)
                new_on_page += 1
                job['checked'] += 1

                # Publish item-level progress. The UI may poll less frequently,
                # but this counter proves that every record in the 100-item
                # catalogue page is visited, not merely record 100/200/300.
                if catalog_total:
                    job['progress'] = min(99, round(job['checked'] / catalog_total * 100, 1))
                job['message'] = (
                    f'در حال بررسی سند {job["checked"]:,} از '
                    f'{catalog_total or "?"}؛ صفحه {page} از {pages_to_scan}؛ '
                    f'{job["found"]} نتیجه منطبق'
                )

                # For title-only searches the REST index already gives us the
                # title. Avoid downloading every full document; fetch only a
                # title candidate. For text searches we must inspect the body.
                title_hit = search_title and matches(item.get('title', ''), query)
                if search_title and not search_text and not title_hit:
                    continue

                try:
                    law = fetch_law(url, session)
                    # Keep the index title as a fallback AND as an additional
                    # title-match source; page templates sometimes expose a
                    # different heading than the search index.
                    index_title = item.get('title', '')
                    if law['title'] == 'قانون یا مقرره' and index_title:
                        law['title'] = index_title

                    law = enrich_law_sections(law)
                    page_title_hit = search_title and matches(law.get('title', ''), query)
                    effective_title_hit = title_hit or page_title_hit
                    text_hit = search_text and law_matches(law, query, False, True)

                    if effective_title_hit or text_hit:
                        locations = []
                        if effective_title_hit:
                            locations.append('عنوان')
                        if search_text:
                            for loc in law_matched_in(law, query, False, True):
                                if loc not in locations:
                                    locations.append(loc)
                        law['matched_in'] = locations
                        job['results'].append(law)
                        job['found'] = len(job['results'])
                except Exception:
                    job['failed_items'] += 1

            job['completed_pages'] = page
            job['progress'] = min(99, round(job['checked'] / max(1, catalog_total) * 100, 1)) if catalog_total else min(99, round(page / max(1, pages_to_scan) * 100, 1))
            job['message'] = (
                f'صفحه {page} بررسی شد؛ {job["checked"]} سند بررسی و '
                f'{job["found"]} نتیجه منطبق یافت شده است.'
            )

            if new_on_page == 0:
                break
            # Be polite to Nezamat and reduce long-run connection resets.
            time.sleep(0.20)

        qnrm = norm(query)

        def _law_rank(item):
            t = norm(item.get('title', ''))
            if t == qnrm:
                return (0, len(t))
            if t.startswith(qnrm):
                return (1, len(t))
            if qnrm in t:
                return (2, len(t))
            return (3, len(t))

        job['results'].sort(key=_law_rank)
        job['found'] = len(job['results'])

        if job['cancel']:
            job['status'] = 'cancelled'
            job['message'] = 'جست‌وجو به درخواست کاربر متوقف شد.'
        else:
            job['status'] = 'done'
            job['progress'] = 100
            job['message'] = (
                f'جست‌وجوی قوانین تکمیل شد. {job["checked"]} سند بررسی شد و '
                f'{job["found"]} نتیجه منطبق یافت شد.'
            )

    except requests.exceptions.Timeout:
        job['status'] = 'error'
        job['message'] = 'ارتباط با منبع قوانین بیش از حد طول کشید. دوباره تلاش کنید.'
    except requests.exceptions.RequestException as e:
        job['status'] = 'error'
        job['message'] = (
            f'ارتباط با نظامات پس از چند تلاش قطع شد. جست‌وجو ناقص است؛ '
            f'{job.get("checked", 0)} سند تا این نقطه بررسی شده است. خطا: {e}'
        )
    except Exception as e:
        job['status'] = 'error'
        job['message'] = 'خطا در جست‌وجوی قوانین و مقررات: ' + str(e)


# =========================================================
# WORKER
# =========================================================

class _VoteJobContext:
    """Keep status messages shared; allow local cleanup to stop retries."""
    def __init__(self, job, stop):
        self.job, self.stop = job, stop

    def get(self, key, default=None):
        if key == 'cancel':
            return self.stop.is_set() or self.job.get(key, default)
        return self.job.get(key, default)

    def __setitem__(self, key, value):
        self.job[key] = value


def _parallel_votes(urls, source_session, job):
    # Only two outstanding futures. Cookies and headers are copied before
    # submission; each fetch owns and closes its own requests.Session.
    stop = threading.Event()
    context = _VoteJobContext(job, stop)
    cookies = source_session.cookies.copy()
    headers = dict(source_session.headers)
    executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix='jri-vote')
    pending = {}
    remaining = iter(urls)

    def fetch_one(url):
        if context.get('cancel'):
            raise InterruptedError('جست‌وجو لغو شد.')
        with make_session() as vote_session:
            vote_session.headers.update(headers)
            vote_session.cookies.update(cookies)
            return fetch_vote(url, vote_session, job=context)

    def fill():
        while len(pending) < 2 and not context.get('cancel'):
            url = next(remaining, None)
            if url is None:
                break
            job['attempted'] += 1
            pending[executor.submit(fetch_one, url)] = url

    try:
        fill()
        while pending:
            if context.get('cancel'):
                return
            done, _ = wait(pending, timeout=0.25, return_when=FIRST_COMPLETED)
            for future in done:
                url = pending.pop(future)
                yield url, future
            fill()
    finally:
        stop.set()
        for future in pending:
            future.cancel()
        executor.shutdown(wait=True, cancel_futures=True)


def worker(
    jid,
    query,
    max_pages,
    search_title,
    search_abstract,
    search_text
):

    job = JOBS[jid]

    session = make_session()
    app.logger.info('JRI JOB_START id=%s build=%s', jid, BUILD_VERSION)
    job['attempted'] = 0
    consecutive_failures = 0

    try:

        job['message'] = (
            'در حال جست‌وجو در سامانه رسمی...'
        )

        first_html = official_search(
            session,
            query,
            search_title,
            search_abstract,
            search_text, job=job
        )

        first_links = get_vote_links(
            first_html
        )

        official_total = extract_total_results(
            first_html
        )

        real_total_pages = extract_total_pages(
            first_html
        )

        if (
            real_total_pages >= 1000
            and query.strip()
        ):

            job['status'] = 'error'

            job['total_pages'] = 0

            job['message'] = (
                'سامانه رسمی نتیجه جست‌وجو را '
                'اعمال نکرد و فهرست کل آرا را برگرداند. '
                'برای جلوگیری از بررسی اشتباه کل سامانه، '
                'جست‌وجو متوقف شد.'
            )

            return

        if not first_links:

            job['status'] = 'done'

            job['total_pages'] = 0

            job['progress'] = 100

            job['message'] = (
                'برای این عبارت نتیجه‌ای '
                'در سامانه رسمی یافت نشد.'
            )

            return

        if real_total_pages <= 0:

            real_total_pages = 1

        # Do not trust the site's PageNumbers selector as the final page count.
        # On ara.jri.ac.ir it can under-report pages (e.g. 165 official hits while
        # the selector exposes only 6 pages).  Estimate from the official hit count
        # and the number of links actually returned on page 1, then keep paging
        # until the official total is collected or the site stops yielding new hits.
        if official_total:
            # The official list uses PAGE_SIZE=25. The site's PageNumbers selector
            # may under-report, so use the official hit count as the stable basis.
            estimated_pages = max(1, math.ceil(official_total / PAGE_SIZE))
            pages_to_scan = min(max(real_total_pages, estimated_pages), max_pages)
        else:
            pages_to_scan = min(real_total_pages, max_pages)

        job['total_pages'] = (
            pages_to_scan
        )

        job['site_total_pages'] = (
            real_total_pages
        )

        job['official_results'] = (
            official_total
        )

        seen = set()
        result_order = {}

        previous_links = None

        current_html = first_html

        for page in range(
            1,
            pages_to_scan + 1
        ):

            if job['cancel']:
                break

            job['current_page'] = page

            job['message'] = (
                f'در حال بررسی صفحه '
                f'{page} از {pages_to_scan}'
            )

            if page == 1:

                html = first_html

            else:

                html = get_page(
                    session,
                    current_html,
                    page,
                    job=job
                )

                current_html = html

            links = get_vote_links(
                html
            )

            # =================================================
            # اگر صفحه آخر خالی برگشت، جست‌وجو موفق تمام شود
            # و نتایج قبلی برای Word حفظ شوند.
            # =================================================

            if not links:
                break

            current_links = set(
                links
            )

            if (
                page > 1
                and previous_links is not None
                and current_links == previous_links
            ):
                # A repeated page means the site has stopped advancing.  Preserve
                # everything already collected instead of converting valid results
                # into an error.
                break

            previous_links = current_links

            new_links = []

            for url in links:

                if url not in seen:

                    result_order[url] = len(result_order)
                    seen.add(url)
                    new_links.append(url)

            with closing(_parallel_votes(new_links, session, job)) as downloads:
                for new_index, (url, future) in enumerate(downloads, 1):

                    if job['cancel']:
                        break

                    try:

                        vote = future.result()

                        consecutive_failures = 0
                        job['checked'] += 1

                        # Validate the official hit against the selected fields.
                        # In particular, a search such as «ماده ۱۷۴» must not accept
                        # a judgment merely because 174 appears in an amount, page
                        # number, case number, etc.
                        official_locations = []
                        if search_title and legal_query_matches(vote.get('title', ''), query):
                            official_locations.append('عنوان')
                        if search_abstract and legal_query_matches(vote.get('abstract', ''), query):
                            official_locations.append('پیام')
                        if search_text and legal_query_matches(vote.get('body', ''), query):
                            official_locations.append('متن رأی')

                        if official_locations:
                            vote['matched_in'] = official_locations
                            job['results'].append(vote)
                            job['results'].sort(key=lambda item: result_order[item['url']])
                            job['found'] = len(job['results'])

                    except requests.exceptions.RequestException as exc:
                        job['failed_items'] += 1
                        consecutive_failures += 1
                        job['last_error'] = str(exc)
                        app.logger.warning('Judgment download failed: %s: %s', url, exc)
                        code = getattr(getattr(exc, 'response', None), 'status_code', None)
                        job['last_error'] = f'HTTP {code}' if code is not None else type(exc).__name__
                        if consecutive_failures % 3 == 0:
                            job['message'] = (
                                f'دریافت چند رأی پیاپی ناموفق بود ({job["last_error"]}). '
                                'پس از ده ثانیه، بررسی پیوندهای بعدی ادامه می‌یابد.'
                            )
                            for _ in range(10):
                                if job['cancel']:
                                    break
                                time.sleep(1)
                    except InterruptedError:
                        raise
                    except Exception:
                        app.logger.exception('Unexpected judgment processing error: %s', url)
                        raise

                    page_fraction = (page - 1 + (new_index / len(new_links))) / pages_to_scan
                    job['progress'] = min(99, round(100 * page_fraction, 1))
                    job['message'] = (
                        f'{job["checked"]} رأی دریافت و بررسی شد؛ '
                        f'{job["found"]} نتیجه منطبق و {job["failed_items"]} خطای دریافت.'
                    )

                    if job.get('last_error'):
                        job['message'] += f' آخرین خطای دریافت: {job["last_error"]}.'

            if job['cancel']:
                break
            job[
                'completed_pages'
            ] = page

            job['progress'] = min(
                99,
                round(
                    page
                    / pages_to_scan
                    * 100,
                    1
                )
            )

            job['message'] = (
                f'صفحه {page} از '
                f'{pages_to_scan} بررسی شد.'
            )

            # The official result count is authoritative. Stop as soon as every
            # unique official result has been collected.
            if official_total is not None and len(seen) >= official_total:
                break

            time.sleep(0.15)

        if job['cancel']:

            job['status'] = (
                'cancelled'
            )

            job['message'] = (
                'جست‌وجو به درخواست '
                'کاربر متوقف شد.'
            )

        elif job['status'] == 'running':
            missing = max(0, official_total - len(seen)) if official_total is not None else 0
            limited = pages_to_scan < real_total_pages
            incomplete = bool(job['failed_items'] or missing or limited)
            job['status'] = 'error' if incomplete else 'done'
            job['progress'] = min(job.get('progress', 0), 99) if incomplete else 100
            prefix = 'جست‌وجو ناقص ماند.' if incomplete else 'جست‌وجو تکمیل شد.'
            job['message'] = (
                f'{prefix} {job["checked"]} رأی دریافت و بررسی شد؛ '
                f'{job["found"]} نتیجه منطبق و {job["failed_items"]} خطای دریافت.'
            )
            if official_total is not None:
                job['message'] += f' سامانه رسمی {official_total} نتیجه اعلام کرد؛ {missing} پیوند هنوز دریافت نشده است.'

            if job.get('last_error'):
                job['message'] += f' آخرین خطای دریافت: {job["last_error"]}.'

    except InterruptedError:
        job['status'] = 'cancelled'
        job['message'] = 'جست‌وجو به درخواست کاربر متوقف شد.'

    except Exception as e:

        job['status'] = 'error'

        job['message'] = (
            f'جست‌وجو به علت خطا متوقف شد. '
            f'نتایج جمع‌آوری‌شده حفظ شده‌اند؛ {job.get("checked", 0)} رأی بررسی و '
            f'{job.get("found", 0)} نتیجه منطبق تا این نقطه ثبت شده است. '
            f'خطا: {e}'
        )

    finally:
        session.close()
        app.logger.info("JRI JOB_END id=%s status=%s checked=%s found=%s failed=%s",
                        jid, job.get('status'), job.get('checked'),
                        job.get('found'), job.get('failed_items'))


# =========================================================
# WORD
# =========================================================

def clean_xml_text(text):
    """
    حذف فقط کاراکترهایی که XML/Word اجازه ذخیره آن‌ها را نمی‌دهد.
    متن فارسی، اعداد، علائم نگارشی و محتوای رأی حفظ می‌شوند.
    """

    if text is None:
        return ''

    text = str(text)

    return ''.join(
        ch for ch in text
        if (
            ch in '\t\n\r'
            or 0x20 <= ord(ch) <= 0xD7FF
            or 0xE000 <= ord(ch) <= 0xFFFD
            or 0x10000 <= ord(ch) <= 0x10FFFF
        )
    )


def _set_run_rtl(run, enabled=True):
    rPr = run._r.get_or_add_rPr()
    rtl_node = rPr.find(qn('w:rtl'))
    if rtl_node is None:
        rtl_node = OxmlElement('w:rtl')
        rPr.append(rtl_node)
    rtl_node.set(qn('w:val'), '1' if enabled else '0')
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for key in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rFonts.set(qn('w:' + key), 'Arial')


def rtl(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pPr = paragraph._p.get_or_add_pPr()
    bidi = pPr.find(qn('w:bidi'))
    if bidi is None:
        bidi = OxmlElement('w:bidi')
        pPr.append(bidi)
    bidi.set(qn('w:val'), '1')
    for run in paragraph.runs:
        _set_run_rtl(run, True)
    return paragraph


def ltr(paragraph):
    """Format literal source filenames left-to-right to avoid bidi reordering."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pPr = paragraph._p.get_or_add_pPr()
    bidi = pPr.find(qn('w:bidi'))
    if bidi is not None:
        pPr.remove(bidi)
    for run in paragraph.runs:
        _set_run_rtl(run, False)
        run.font.name = 'Arial'
        run.font.size = Pt(9)
    return paragraph


def set_doc_styles(doc):
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)
    normal = doc.styles['Normal']
    normal.font.name = 'Arial'
    normal.font.size = Pt(11)
    for style_name, size in (('Title', 20), ('Heading 1', 15), ('Heading 2', 12)):
        style = doc.styles[style_name]
        style.font.name = 'Arial'
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(31, 65, 100)


def fa_digits(value):
    return str(value).translate(str.maketrans('0123456789', '۰۱۲۳۴۵۶۷۸۹'))


def make_doc(jid):
    job = JOBS[jid]
    doc = Document()
    set_doc_styles(doc)
    is_laws = job.get('source_id') == QAVANIN_SOURCE_ID
    is_unification = job.get('source_id') == UNIFICATION_SOURCE_ID

    heading = (
        'قوانین و مقررات یافت‌شده' if is_laws else
        'نتایج جست‌وجوی آرای وحدت رویه' if is_unification else
        'آرای قضایی یافت‌شده'
    )
    rtl(doc.add_heading(clean_xml_text(heading), 0))
    rtl(doc.add_paragraph(clean_xml_text(f"منبع: {job['source_name']}")))
    rtl(doc.add_paragraph(clean_xml_text(f"عبارت جست‌وجو: {job['query']}")))

    places = []
    if job['search_title']:
        places.append('عنوان رأی' if is_unification else 'عنوان')
    if job['search_abstract']:
        places.append('پیام')
    if job['search_text']:
        places.append('متن کامل رأی' if is_unification else
                      'متن کامل سند + تحقیق/تنقیح/مرتبط' if is_laws else 'متن رأی')

    rtl(doc.add_paragraph(clean_xml_text('محل جست‌وجو: ' + '، '.join(places))))
    checked_label = 'رکوردهای بانک بررسی‌شده' if is_unification else ('اسناد بررسی‌شده' if is_laws else 'آرای بررسی‌شده')
    rtl(doc.add_paragraph(clean_xml_text(f"تعداد نتایج منطبق: {fa_digits(len(job['results']))}")))
    rtl(doc.add_paragraph(clean_xml_text(f"{checked_label}: {fa_digits(job['checked'])}")))

    if job['status'] == 'cancelled':
        rtl(doc.add_paragraph(clean_xml_text('توجه: جست‌وجو پیش از تکمیل توسط کاربر متوقف شده است.')))
    if job['status'] == 'error':
        rtl(doc.add_paragraph(clean_xml_text('نتایج ناقص: ' + job.get('message', ''))))

    for i, item in enumerate(job['results'], 1):
        if is_unification and i > 1:
            doc.add_page_break()
        title = clean_xml_text(f"{fa_digits(i)}. {item.get('title', '')}")
        rtl(doc.add_heading(title, 1))

        locations = item.get('matched_in', [])
        if locations:
            rtl(doc.add_paragraph(clean_xml_text('عبارت موردنظر در: ' + '، '.join(locations))))

        if is_unification:
            meta = []
            if item.get('decision_number') is not None:
                meta.append('شماره رأی: ' + fa_digits(item['decision_number']))
            if item.get('decision_date'):
                meta.append('تاریخ رأی: ' + fa_digits(item['decision_date']))
            if item.get('source_page') is not None:
                page_text = fa_digits(item['source_page'])
                if item.get('source_page_end') and item['source_page_end'] != item['source_page']:
                    page_text += ' تا ' + fa_digits(item['source_page_end'])
                meta.append('صفحه منبع: ' + page_text)
            meta.append('تطبیق متن با تصویر PDF: ' + ('تأیید شده' if item.get('image_verified') else 'ثبت نشده'))
            rtl(doc.add_paragraph(clean_xml_text('  |  '.join(meta))))
            if item.get('source_filename'):
                rtl(doc.add_paragraph(clean_xml_text('نام دقیق فایل PDF منبع:')))
                # Keep the exact filename, allow mobile Word to wrap at underscores,
                # and retain Persian right-to-left reading order.
                visible_filename = str(item['source_filename']).replace('_', '_\u200b')
                filename_paragraph = doc.add_paragraph(clean_xml_text(visible_filename))
                filename_paragraph.paragraph_format.space_after = Pt(4)
                rtl(filename_paragraph)
        elif is_laws:
            meta = []
            if item.get('approval_date'):
                meta.append('تاریخ تصویب: ' + item['approval_date'])
            if item.get('publication_date'):
                meta.append('تاریخ انتشار: ' + item['publication_date'])
            if item.get('document_number'):
                meta.append('شماره: ' + item['document_number'])
            if item.get('category'):
                meta.append('دسته: ' + item['category'])
            for line in meta:
                rtl(doc.add_paragraph(clean_xml_text(line)))
        elif item.get('abstract'):
            rtl(doc.add_paragraph(clean_xml_text('پیام رأی: ' + item['abstract'])))

        body = clean_xml_text(item.get('body', ''))
        body_paragraph = doc.add_paragraph(body)
        body_paragraph.paragraph_format.line_spacing = 1.25
        body_paragraph.paragraph_format.space_after = Pt(8)
        rtl(body_paragraph)
        if item.get('url'):
            source_label = 'منبع سند: ' if is_laws else 'منبع رسمی: '
            rtl(doc.add_paragraph(clean_xml_text(source_label + item.get('url', ''))))

    path = f'/tmp/{jid}.docx'
    doc.save(path)
    return path



# =========================================================
# CLOSED-SOURCE JUDICIAL PRACTICE ANALYSIS
# =========================================================

CLOSED_SOURCE_ANALYSIS_INSTRUCTIONS = """
وظیفه تو فقط استخراج، مقایسه، دسته‌بندی و گزارش محتوای آرای قضاییِ موجود در ورودی است.
تو در این کار حق اظهارنظر حقوقی مستقل نداری.

قواعد قطعی:
- فقط از عبارت جست‌وجوی کاربر و آرای موجود در همین ورودی استفاده کن.
- استفاده از دانش قبلی مدل، حافظه، اینترنت، قوانین، آرای دیگر، نظریات حقوقی یا هر منبع خارج از ورودی ممنوع است.
- هیچ ماده قانونی، متن قانون، رأی، تعریف، قاعده، استدلال یا واقعیتی را از خودت اضافه، اصلاح یا تکمیل نکن.
- اگر چیزی در آرای ورودی نیست، صریحاً بنویس: «در آرای بازیابی‌شده اطلاعات کافی برای تعیین این موضوع وجود ندارد.»
- هر نتیجه تحلیلی مهم باید به رأی یا آرای مشخص همین مجموعه با شناسه [J1]، [J2] و ... ارجاع داشته باشد.
- ادعای خواهان/شاکی، دفاع خوانده/طرف شکایت، استدلال مرجع و نتیجه رأی را با هم مخلوط نکن.
- از تعداد محدود آرای ورودی درباره کل رویه قضایی ایران نتیجه کلی نگیر. فقط درباره «آرای بازیابی‌شده» یا «مجموعه مورد بررسی» صحبت کن.
- اگر آرایی با هم متفاوت یا متعارض‌اند، اختلاف را گزارش کن؛ آن را حل نکن و نظر شخصی نده.
- خلاصه هر رأی باید ساده، کامل و وفادار به همان متن باشد و هیچ مطلبی خارج از آن وارد نشود.
- متن کامل آرا را در پاسخ تولید نکن. برنامه آن بخش را مستقیماً از داده رسمی اضافه می‌کند.

گزارش را دقیقاً با این ساختار فارسی تهیه کن:
1. خلاصه اجرایی آرای بازیابی‌شده
2. موضوعات اصلی مطرح‌شده در آرا
3. الگوها و گرایش‌های مشاهده‌شده در آرای بازیابی‌شده (با تعداد و ارجاع)
4. نحوه کاربرد عبارت یا ماده جست‌وجوشده در آرا
5. شرایط و استدلال‌های همراه با پذیرش ادعا یا استناد
6. شرایط و استدلال‌های همراه با رد ادعا یا استناد
7. ادعاها و استدلال‌های خواهان/شاکی و خوانده/طرف شکایت و نحوه برخورد مرجع با آنها
8. اختلاف دیدگاه‌ها، استثناها و موارد متفاوت
9. نمونه آرا برای هر الگوی مشاهده‌شده با مشخصات موجود در ورودی
10. جمع‌بندی صرفاً بر اساس همین مجموعه
11. خلاصه ساده و کامل تک‌تک آرا، به ترتیب J1 تا آخر

در بخش 11 برای هر رأی، تا جایی که واقعاً در متن وجود دارد، موضوع پرونده، خواسته/ادعا، دفاع، استدلال مرجع و نتیجه را به زبان ساده توضیح بده. اگر هر کدام در متن مشخص نیست، همان را اعلام کن.
"""


def _responses_output_text(data):
    parts = []
    for item in data.get('output', []) or []:
        if item.get('type') != 'message':
            continue
        for content in item.get('content', []) or []:
            if content.get('type') == 'output_text' and content.get('text'):
                parts.append(content['text'])
    return '\n'.join(parts).strip()


def _analysis_input(job):
    blocks = [
        'عبارت جست‌وجوی کاربر: ' + job.get('query', ''),
        'تعداد آرای بازیابی‌شده: ' + str(len(job.get('results', []))),
        ''
    ]
    for i, vote in enumerate(job.get('results', []), 1):
        blocks.extend([
            f'===== [J{i}] =====',
            'عنوان: ' + (vote.get('title') or ''),
            'پیام رأی: ' + (vote.get('abstract') or ''),
            'محل انطباق عبارت: ' + '، '.join(vote.get('matched_in', []) or []),
            'نشانی رسمی: ' + (vote.get('url') or ''),
            'متن رأیِ بازیابی‌شده:',
            vote.get('body') or vote.get('text') or '',
            ''
        ])
    return '\n'.join(blocks)


def run_judicial_analysis(source_jid, aid):
    analysis_job = ANALYSIS_JOBS[aid]
    try:
        source_job = JOBS.get(source_jid)
        if not source_job:
            raise RuntimeError('نتایج جست‌وجو روی سرور موجود نیست.')
        if source_job.get('source_id') != SOURCE_ID:
            raise RuntimeError('تحلیل رویه قضایی فقط برای آرای قضایی فعال است.')
        if not source_job.get('results'):
            raise RuntimeError('رأیی برای تحلیل وجود ندارد.')

        api_key = (os.getenv('OPENAI_API_KEY') or '').strip()
        if not api_key:
            raise RuntimeError('OPENAI_API_KEY روی سرور تنظیم نشده است.')

        analysis_job['message'] = 'در حال تحلیل فقط بر اساس آرای بازیابی‌شده...'
        payload = {
            'model': (os.getenv('OPENAI_ANALYSIS_MODEL') or 'gpt-5.6-luna').strip(),
            'instructions': CLOSED_SOURCE_ANALYSIS_INSTRUCTIONS,
            'input': _analysis_input(source_job),
            'reasoning': {'effort': 'medium'},
            'text': {'verbosity': 'high'},
            'max_output_tokens': 120000,
            'store': False
        }
        response = requests.post(
            'https://api.openai.com/v1/responses',
            headers={
                'Authorization': 'Bearer ' + api_key,
                'Content-Type': 'application/json'
            },
            json=payload,
            timeout=1200
        )
        if response.status_code >= 400:
            try:
                detail = response.json().get('error', {}).get('message', response.text)
            except Exception:
                detail = response.text
            raise RuntimeError('خطای سرویس تحلیل: ' + str(detail)[:1500])

        report = _responses_output_text(response.json())
        if not report:
            raise RuntimeError('سرویس تحلیل گزارش متنی برنگرداند.')

        analysis_job['report'] = report
        analysis_job['status'] = 'done'
        analysis_job['progress'] = 100
        analysis_job['message'] = 'تحلیل رویه قضایی تکمیل شد.'
    except Exception as e:
        analysis_job['status'] = 'error'
        analysis_job['message'] = str(e)


def make_analysis_doc(aid):
    analysis_job = ANALYSIS_JOBS[aid]
    source_job = JOBS[analysis_job['source_job_id']]
    doc = Document()

    rtl(doc.add_heading(clean_xml_text('تحلیل رویه قضایی'), 0))
    rtl(doc.add_paragraph(clean_xml_text(
        'این گزارش فقط بر اساس آرای بازیابی‌شده در همین جست‌وجو تهیه شده است. '
        'مدل اجازه استفاده از منبع یا دانش حقوقی خارج از این مجموعه را نداشته است.'
    )))
    rtl(doc.add_paragraph(clean_xml_text('عبارت جست‌وجو: ' + source_job.get('query', ''))))
    rtl(doc.add_paragraph(clean_xml_text('تعداد آرا: ' + str(len(source_job.get('results', []))))))

    for line in (analysis_job.get('report') or '').splitlines():
        line = line.strip()
        if not line:
            continue
        if re.match(r'^#{1,6}\s+', line):
            line = re.sub(r'^#{1,6}\s+', '', line)
            rtl(doc.add_heading(clean_xml_text(line), 1))
        elif re.match(r'^\d+\.\s+', line):
            rtl(doc.add_heading(clean_xml_text(line), 1))
        else:
            rtl(doc.add_paragraph(clean_xml_text(line)))

    doc.add_page_break()
    rtl(doc.add_heading(clean_xml_text('12. متن کامل آرای بازیابی‌شده'), 0))
    rtl(doc.add_paragraph(clean_xml_text(
        'متن‌های این بخش توسط هوش مصنوعی تولید، خلاصه، اصلاح یا بازنویسی نشده‌اند؛ '
        'مستقیماً از متن قابل مشاهده صفحه رسمی هر رأی درج شده‌اند.'
    )))

    for i, vote in enumerate(source_job.get('results', []), 1):
        rtl(doc.add_heading(clean_xml_text(f'رأی J{i}: {vote.get("title", "رأی قضایی")}'), 1))
        rtl(doc.add_paragraph(clean_xml_text('منبع رسمی: ' + (vote.get('url') or ''))))
        raw = vote.get('raw_official_text') or vote.get('text') or ''
        # No normalization or AI processing: only XML-invalid control characters
        # are removed because Word cannot store them.
        rtl(doc.add_paragraph(clean_xml_text(raw)))
        doc.add_page_break()

    path = f'/tmp/analysis-{aid}.docx'
    doc.save(path)
    return path


@app.post('/api/analyze/<jid>')
def start_judicial_analysis(jid):
    job = JOBS.get(jid)
    if not job:
        return jsonify(error='نتایج جست‌وجو یافت نشد.'), 404
    if job.get('source_id') != SOURCE_ID:
        return jsonify(error='این قابلیت فقط برای آرای قضایی است.'), 400
    if job.get('status') not in ('done', 'cancelled'):
        return jsonify(error='ابتدا جست‌وجوی آرا باید پایان یابد.'), 400
    if not job.get('results'):
        return jsonify(error='رأیی برای تحلیل وجود ندارد.'), 400

    aid = str(uuid.uuid4())
    ANALYSIS_JOBS[aid] = {
        'analysis_id': aid,
        'source_job_id': jid,
        'status': 'running',
        'progress': 1,
        'message': 'تحلیل آغاز شد.',
        'report': ''
    }
    threading.Thread(
        target=run_judicial_analysis,
        args=(jid, aid),
        daemon=False
    ).start()
    return jsonify(analysis_id=aid)


@app.get('/api/analysis/status/<aid>')
def judicial_analysis_status(aid):
    analysis_job = ANALYSIS_JOBS.get(aid)
    if not analysis_job:
        return jsonify(error='تحلیل یافت نشد.'), 404
    return jsonify(
        analysis_id=aid,
        status=analysis_job.get('status'),
        progress=analysis_job.get('progress', 0),
        message=analysis_job.get('message', '')
    )


@app.get('/api/analysis/report/<aid>')
def judicial_analysis_report(aid):
    analysis_job = ANALYSIS_JOBS.get(aid)
    if not analysis_job:
        return jsonify(error='تحلیل یافت نشد.'), 404
    if analysis_job.get('status') != 'done':
        return jsonify(error='تحلیل هنوز تکمیل نشده است.'), 409

    source_job = JOBS.get(analysis_job['source_job_id'])
    judgments = []
    for i, vote in enumerate(source_job.get('results', []), 1):
        judgments.append({
            'id': f'J{i}',
            'title': vote.get('title', ''),
            'url': vote.get('url', ''),
            'raw_official_text': vote.get('raw_official_text') or vote.get('text') or ''
        })

    return jsonify(
        query=source_job.get('query', ''),
        count=len(judgments),
        report=analysis_job.get('report', ''),
        judgments=judgments
    )


@app.get('/api/analysis/download/<aid>')
def judicial_analysis_download(aid):
    analysis_job = ANALYSIS_JOBS.get(aid)
    if not analysis_job or analysis_job.get('status') != 'done':
        return 'Not found', 404
    return send_file(
        make_analysis_doc(aid),
        as_attachment=True,
        download_name='judicial-practice-analysis.docx'
    )


# =========================================================
# ROUTES
# =========================================================

@app.get('/')
def home():

    return render_template(
        'index.html'
    )


@app.post('/api/search')
def start():

    data = request.get_json(
        force=True
    )

    query = (
        data.get('query')
        or ''
    ).strip()

    search_title = bool(
        data.get(
            'search_title',
            True
        )
    )

    search_abstract = bool(
        data.get(
            'search_abstract',
            False
        )
    )

    search_text = bool(
        data.get(
            'search_text',
            False
        )
    )

    if not query:

        return jsonify(
            error=(
                'عبارت جست‌وجو الزامی است'
            )
        ), 400

    if not (
        search_title
        or search_abstract
        or search_text
    ):

        return jsonify(
            error=(
                'حداقل یکی از گزینه‌های '
                'عنوان، پیام یا متن رأی '
                'را انتخاب کنید.'
            )
        ), 400

    try:

        max_pages = int(
            data.get(
                'max_pages',
                1100
            )
        )

    except Exception:

        max_pages = 1100

    max_pages = min(
        max(
            max_pages,
            1
        ),
        1100
    )

    jid = str(
        uuid.uuid4()
    )

    JOBS[jid] = {

        'job_id': jid,

        'source_id':
            SOURCE_ID,

        'source_name':
            SOURCE_NAME,

        'query':
            query,

        'search_title':
            search_title,

        'search_abstract':
            search_abstract,

        'search_text':
            search_text,

        'status':
            'running',

        'cancel':
            False,

        'checked':
            0,

        'found':
            0,

        'failed_items':
            0,

        'current_page':
            0,

        'completed_pages':
            0,

        'total_pages':
            0,

        'site_total_pages':
            0,

        'official_results':
            None,

        'progress':
            0,

        'results':
            [],

        'message':
            'جست‌وجو آغاز شد.'
    }

    threading.Thread(
        target=worker,
        args=(
            jid,
            query,
            max_pages,
            search_title,
            search_abstract,
            search_text
        ),
        daemon=False
    ).start()

    return jsonify(
        job_id=jid,
        source_id=SOURCE_ID
    )


@app.post('/api/unification/search')
def search_unification():
    data = request.get_json(force=True)
    query = (data.get('query') or '').strip()
    search_title = bool(data.get('search_title', True))
    search_text = bool(data.get('search_text', False))

    if not query:
        return jsonify(error='عبارت جست‌وجو الزامی است.'), 400
    if not (search_title or search_text):
        return jsonify(error='حداقل یکی از گزینه‌های عنوان رأی یا متن رأی را انتخاب کنید.'), 400

    try:
        db_uri = 'file:' + UNIFICATION_DB_PATH + '?mode=ro'
        with closing(sqlite3.connect(db_uri, uri=True, timeout=10)) as conn:
            conn.row_factory = sqlite3.Row
            records = conn.execute(
                'SELECT d.id, d.number, d.year, d.topic, d.raw_text, d.verification_status, p.date, p.source_filename, p.page_start, p.page_end, p.image_verified '
                'FROM decisions AS d JOIN decision_provenance AS p ON p.decision_id = d.id '
                'WHERE p.image_verified = 1 ORDER BY d.year DESC, d.number DESC, d.id'
            ).fetchall()
    except Exception:
        app.logger.exception('Unable to read unification SQLite database')
        return jsonify(error='خواندن بانک SQLite ممکن نشد. مسیر فایل بانک را بررسی کنید.'), 500

    results = []
    for row in records:
        fields = []
        if search_title:
            fields.append(row['topic'] or '')
        if search_text:
            fields.append(row['raw_text'] or '')
        if not any(legal_query_matches(field, query) for field in fields):
            continue

        results.append({
            'title': row['topic'] or f"رأی وحدت رویه شماره {row['number']}",
            'body': row['raw_text'] or '',
            'decision_number': row['number'],
            'decision_year': row['year'],
            'decision_date': row['date'],
            'source_filename': row['source_filename'],
            'source_page': row['page_start'],
            'source_page_end': row['page_end'],
            'verification_status': row['verification_status'],
            'image_verified': bool(row['image_verified']),
            'url': ''
        })

    jid = str(uuid.uuid4())
    total = len(records)
    JOBS[jid] = {
        'job_id': jid,
        'source_id': UNIFICATION_SOURCE_ID,
        'source_name': UNIFICATION_SOURCE_NAME,
        'query': query,
        'search_title': search_title,
        'search_abstract': False,
        'search_text': search_text,
        'status': 'done',
        'cancel': False,
        'checked': total,
        'found': len(results),
        'failed_items': 0,
        'current_page': 1 if total else 0,
        'completed_pages': 1 if total else 0,
        'total_pages': 1 if total else 0,
        'site_total_pages': 1 if total else 0,
        'official_results': total,
        'progress': 100,
        'results': results,
        'message': f"جست‌وجوی بانک محلی پایان یافت؛ {total} رأی بررسی شد و {len(results)} نتیجه منطبق یافت شد."
    }
    return jsonify(job_id=jid, source_id=UNIFICATION_SOURCE_ID)


def qavanin_diagnostic(session=None):
    """Inspect Nezamat's live WordPress REST registration from Render.

    This does not guess a post type. It asks /wp/v2/types which content types
    are exposed through REST, then probes each collection's first page and
    records the server-reported totals. It also records the generic search
    index totals/subtypes for comparison.
    """
    session = session or make_qavanin_session()
    report = {
        'base': QAVANIN_BASE,
        'types': [],
        'search_index': {},
        'errors': []
    }

    try:
        r = session.get(
            urljoin(QAVANIN_BASE, '/wp-json/wp/v2/types'),
            timeout=35,
            allow_redirects=True
        )
        r.raise_for_status()
        types = r.json() if isinstance(r.json(), dict) else {}
    except Exception as e:
        report['errors'].append('types: ' + repr(e))
        types = {}

    for slug, info in types.items():
        if not isinstance(info, dict):
            continue
        rest_base = (info.get('rest_base') or slug or '').strip('/')
        row = {
            'slug': slug,
            'name': info.get('name') or '',
            'rest_base': rest_base,
            'viewable': info.get('viewable'),
            'total': None,
            'total_pages': None,
            'sample_count': 0,
            'sample_titles': [],
            'error': None,
        }
        if rest_base:
            try:
                rr = session.get(
                    urljoin(QAVANIN_BASE, '/wp-json/wp/v2/' + rest_base),
                    params={'page': 1, 'per_page': 5},
                    timeout=35,
                    allow_redirects=True
                )
                rr.raise_for_status()
                data = rr.json()
                if isinstance(data, list):
                    row['sample_count'] = len(data)
                    for item in data[:5]:
                        if not isinstance(item, dict):
                            continue
                        raw = item.get('title') or item.get('name') or ''
                        if isinstance(raw, dict):
                            raw = raw.get('rendered', '')
                        title = norm(BeautifulSoup(unescape(str(raw)), 'html.parser').get_text(' ', strip=True))
                        if title:
                            row['sample_titles'].append(title)
                try:
                    row['total'] = int(rr.headers.get('X-WP-Total', '') or 0)
                except Exception:
                    row['total'] = 0
                try:
                    row['total_pages'] = int(rr.headers.get('X-WP-TotalPages', '') or 0)
                except Exception:
                    row['total_pages'] = 0
            except Exception as e:
                row['error'] = repr(e)
        report['types'].append(row)

    try:
        sr = session.get(
            urljoin(QAVANIN_BASE, '/wp-json/wp/v2/search'),
            params={'page': 1, 'per_page': 100, 'type': 'post', '_fields': 'id,title,url,subtype'},
            timeout=35,
            allow_redirects=True
        )
        sr.raise_for_status()
        data = sr.json()
        subtype_counts = {}
        if isinstance(data, list):
            for item in data:
                if isinstance(item, dict):
                    st = (item.get('subtype') or '(empty)').strip()
                    subtype_counts[st] = subtype_counts.get(st, 0) + 1
        report['search_index'] = {
            'returned': len(data) if isinstance(data, list) else 0,
            'total': int(sr.headers.get('X-WP-Total', '') or 0),
            'total_pages': int(sr.headers.get('X-WP-TotalPages', '') or 0),
            'subtypes_first_100': subtype_counts,
        }
    except Exception as e:
        report['errors'].append('search: ' + repr(e))

    report['types'].sort(key=lambda x: (-(x.get('total') or 0), x.get('slug') or ''))
    return report


@app.get('/api/qavanin/diagnostic')
def qavanin_diagnostic_route():
    try:
        return jsonify(qavanin_diagnostic())
    except Exception as e:
        return jsonify(error=repr(e)), 500


@app.post('/api/qavanin/search')
def start_qavanin():
    data = request.get_json(force=True)

    query = (data.get('query') or '').strip()
    search_title = bool(data.get('search_title', True))
    search_text = bool(data.get('search_text', False))

    if not query:
        return jsonify(error='عبارت جست‌وجو الزامی است'), 400

    if not (search_title or search_text):
        return jsonify(
            error='حداقل یکی از گزینه‌های عنوان یا متن قانون را انتخاب کنید.'
        ), 400

    try:
        max_pages = int(data.get('max_pages', 1100))
    except Exception:
        max_pages = 1100

    max_pages = min(max(max_pages, 1), 1100)

    jid = str(uuid.uuid4())

    JOBS[jid] = {
        'job_id': jid,
        'source_id': QAVANIN_SOURCE_ID,
        'source_name': QAVANIN_SOURCE_NAME,
        'query': query,
        'search_title': search_title,
        'search_abstract': False,
        'search_text': search_text,
        'status': 'running',
        'cancel': False,
        'checked': 0,
        'found': 0,
        'failed_items': 0,
        'current_page': 0,
        'completed_pages': 0,
        'total_pages': 0,
        'site_total_pages': 0,
        'official_results': None,
        'progress': 0,
        'results': [],
        'message': 'جست‌وجوی قوانین آغاز شد.'
    }

    threading.Thread(
        target=qavanin_worker,
        args=(
            jid,
            query,
            max_pages,
            search_title,
            search_text
        ),
        daemon=True
    ).start()

    return jsonify(
        job_id=jid,
        source_id=QAVANIN_SOURCE_ID
    )


@app.get('/api/status/<jid>')
def status(jid):

    job = JOBS.get(
        jid
    )

    if not job:

        return jsonify(
            error='یافت نشد'
        ), 404

    return jsonify(

        job_id=
            job['job_id'],

        source_id=
            job['source_id'],

        source_name=
            job['source_name'],

        status=
            job['status'],

        checked=
            job['checked'],

        found=
            job['found'],

        failed_items=
            job['failed_items'],

        current_page=
            job['current_page'],

        completed_pages=
            job['completed_pages'],

        total_pages=
            job['total_pages'],

        progress=
            job['progress'],

        message=
            job['message']
    )


@app.post('/api/cancel/<jid>')
def cancel(jid):

    job = JOBS.get(
        jid
    )

    if not job:

        return jsonify(
            error='یافت نشد'
        ), 404

    job['cancel'] = True

    return jsonify(
        ok=True
    )


@app.get('/api/download/<jid>')
def download(jid):

    if jid not in JOBS:

        return (
            'Not found',
            404
        )

    job = JOBS[jid]

    filename = (
        'national-laws-and-regulations.docx'
        if job.get('source_id') == QAVANIN_SOURCE_ID
        else 'unification-decisions.docx'
        if job.get('source_id') == UNIFICATION_SOURCE_ID
        else 'national-judicial-decisions.docx'
    )

    return send_file(
        make_doc(jid),
        as_attachment=True,
        download_name=filename
    )


if __name__ == '__main__':
    app.run(
        host='0.0.0.0',
        port=int(
            os.getenv(
                'PORT',
                5000
            )
        )
    )
