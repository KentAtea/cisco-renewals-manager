"""#203: fast "i dag" i testene, så resultatet ikke afhænger af, hvilken dag testen køres.

Brug (øverst i en test, før dagens dato bruges første gang):
    import fixed_today
    T = fixed_today.install('2026-12-15')   # standarddagen for netop denne test

- Er miljøvariablen CRM_TEST_TODAY sat (ÅÅÅÅ-MM-DD), bruges den i stedet for standarddagen. Sådan kører
  tests/datoskift_203_test.py den samme test på kvartalsskift og andre kritiske dage.
- datetime.date.today() og datetime.datetime.now() giver derefter den faste dag – i testen og i programmets moduler,
  som alle slår datoen op gennem datetime-modulet. Klokkeslættet er det rigtige.
- CRM_TEST_TODAY sættes også, så deadlines.today() (programmets eksisterende testkrog) giver samme dag.
Kun til test. Programmet selv ændres ikke."""
import os, datetime as _dt

_REAL_DATE, _REAL_DT = _dt.date, _dt.datetime


def install(default):
    day = os.environ.get('CRM_TEST_TODAY', '').strip() or default
    fix = _REAL_DATE.fromisoformat(day)

    class FixedDate(_REAL_DATE):
        @classmethod
        def today(cls):
            return cls(fix.year, fix.month, fix.day)

    class FixedDateTime(_REAL_DT):
        @classmethod
        def now(cls, tz=None):
            r = _REAL_DT.now(tz)
            return cls.combine(fix, r.time(), tzinfo=r.tzinfo)

        @classmethod
        def today(cls):
            return cls.now()

    _dt.date, _dt.datetime = FixedDate, FixedDateTime
    os.environ['CRM_TEST_TODAY'] = fix.isoformat()
    print(f'(Fast dato i testen: {fix.isoformat()})', flush=True)
    return FixedDate.today()


def cisco_quarter_start(day):
    """Første dag i Cisco-kvartalet, som dagen ligger i (Q1 aug–okt, Q2 nov–jan, Q3 feb–apr, Q4 maj–jul).
    Beregnes her uafhængigt af programmet, så testene ikke kontrollerer programmet med dets egen regel."""
    if day.month == 1:
        return _REAL_DATE(day.year - 1, 11, 1)
    m = max(x for x in (2, 5, 8, 11) if x <= day.month)
    return _REAL_DATE(day.year, m, 1)


def add_quarters(start, n):
    """Første dag i kvartalet n kvartaler efter (eller før, n < 0) kvartalet, der starter på start."""
    k = start.year * 12 + (start.month - 1) + 3 * n
    return _REAL_DATE(k // 12, k % 12 + 1, 1)
