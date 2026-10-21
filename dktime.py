"""v1.25.1: dansk dato og tid (Europe/Copenhagen) uden ekstra pakker.

Pythons zoneinfo kræver på Windows ofte pakken tzdata, som programmet ikke har (kun standardbiblioteket). Derfor regnes
sommertid efter EU-reglen: fra sidste søndag i marts kl. 01:00 UTC til sidste søndag i oktober kl. 01:00 UTC er Danmark
UTC+2, ellers UTC+1.
"""
import datetime

UTC = datetime.timezone.utc


def _last_sunday(year, month):
    d = datetime.date(year, month, 31)
    return d - datetime.timedelta(days=(d.weekday() + 1) % 7)


def offset(utc_dt):
    """Dansk forskydning fra UTC (1 eller 2 timer) for et tidspunkt i UTC."""
    y = utc_dt.year
    start = datetime.datetime.combine(_last_sunday(y, 3), datetime.time(1), UTC)
    end = datetime.datetime.combine(_last_sunday(y, 10), datetime.time(1), UTC)
    return datetime.timedelta(hours=2 if start <= utc_dt < end else 1)


def now(utc_now=None):
    """Dansk lokal tid (uden tidszone-objekt). utc_now kan gives i tests."""
    u = utc_now or datetime.datetime.now(UTC)
    if u.tzinfo is None:
        u = u.replace(tzinfo=UTC)
    u = u.astimezone(UTC)
    return (u + offset(u)).replace(tzinfo=None)


def today(utc_now=None):
    return now(utc_now).date()


def monday(d):
    return d - datetime.timedelta(days=d.weekday())
