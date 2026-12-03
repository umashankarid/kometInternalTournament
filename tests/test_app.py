import io
import re
from datetime import date, timedelta

import pytest
from openpyxl import load_workbook

from app import create_app

ADMIN = ('admin@example.com', 'adminpass1')


@pytest.fixture()
def app(tmp_path):
    return create_app({
        'DATA_DIR': str(tmp_path), 'SECRET_KEY': 'test', 'TESTING': True,
        'ADMIN_EMAIL': ADMIN[0], 'ADMIN_PASSWORD': ADMIN[1],
    })


@pytest.fixture()
def client(app):
    return app.test_client()


def token(client, path=None):
    """Return the session CSRF token (works whether or not the user is logged in)."""
    with client.session_transaction() as sess:
        sess.setdefault('_csrf', 'testtoken')
        return sess['_csrf']


def test_forms_render_csrf_token(client):
    for path in ('/login', '/register'):
        html = client.get(path).get_data(as_text=True)
        assert re.search(r'name="_csrf" value="[0-9a-f]{32}"', html)


def post(client, path, data=None, page='/login', **kw):
    data = dict(data or {})
    data['_csrf'] = token(client, page)
    return client.post(path, data=data, **kw)


def login(client, email, password):
    return post(client, '/login', {'email': email, 'password': password})


def signup(client, email='p1@example.com', name='Player One', age_group='Senior'):
    return post(client, '/register', {
        'name': name, 'email': email, 'phone': '+46 70 123 4567', 'gender': 'Female',
        'age_group': age_group, 'password': 'password1', 'password2': 'password1'}, page='/register')


def iso(days):
    return (date.today() + timedelta(days=days)).isoformat()


def make_tournament(client, name='Spring Open', reg=5, cancel=3, start=10, end=11, fmt='standard'):
    r = post(client, '/admin/tournament/new', {
        'name': name, 'start_date': iso(start), 'end_date': iso(end),
        'registration_deadline': iso(reg), 'cancellation_deadline': iso(cancel), 'format': fmt,
        'cat_name': ['Singles', 'Doubles', 'Mixed Doubles'], 'cat_type': ['singles', 'doubles', 'mixed'],
    }, page='/admin/tournament/new')
    assert r.status_code == 302
    return int(r.headers['Location'].rstrip('/').split('/')[-1])


def category_ids(app, tid):
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    rows = conn.execute('SELECT name, id FROM categories WHERE tournament_id = ?', (tid,)).fetchall()
    conn.close()
    return dict(rows)


def test_startup_is_idempotent_for_concurrent_workers(app, tmp_path):
    """Several gunicorn workers call create_app() on the same fresh DB."""
    for _ in range(3):
        create_app({'DATA_DIR': str(tmp_path), 'SECRET_KEY': 'test',
                    'ADMIN_EMAIL': ADMIN[0], 'ADMIN_PASSWORD': ADMIN[1]})
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    assert conn.execute('SELECT COUNT(*) FROM users WHERE is_admin = 1').fetchone()[0] == 1
    conn.close()


def test_health(client):
    assert client.get('/api/health').get_json()['status'] == 'healthy'


def test_csrf_required(client):
    assert client.post('/login', data={'email': 'a@b.c', 'password': 'x'}).status_code == 400


def test_signup_validation_and_duplicate(client):
    bad = post(client, '/register', {'name': '', 'email': 'nope', 'phone': 'x', 'gender': '', 'age_group': 'Teen',
                                     'password': 'short', 'password2': 'other'}, page='/register')
    assert bad.status_code == 200
    assert signup(client).status_code == 302
    post(client, '/logout')
    dup = signup(client)
    assert dup.status_code == 200 and b'already exists' in dup.data


def test_non_admin_forbidden_and_anonymous_redirected(client):
    assert client.get('/admin').status_code == 302
    signup(client)
    assert client.get('/admin').status_code == 403
    assert client.get('/admin/export.xlsx').status_code == 403


def test_admin_login_creates_tournament_with_categories(app, client):
    assert login(client, *ADMIN).status_code == 302
    tid = make_tournament(client)
    cats = category_ids(app, tid)
    assert set(cats) == {'Singles', 'Doubles', 'Mixed Doubles'}
    assert b'Spring Open' in client.get('/admin').data


def test_tournament_date_validation(client):
    login(client, *ADMIN)
    r = post(client, '/admin/tournament/new', {
        'name': 'Bad', 'start_date': iso(5), 'end_date': iso(4),
        'registration_deadline': iso(9), 'cancellation_deadline': iso(2)}, page='/admin/tournament/new')
    assert r.status_code == 200
    assert b'End date cannot be before' in r.data and b'Registration deadline must be' in r.data


def test_user_registration_flow_partner_optional_and_cancel(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    cats = category_ids(app, tid)
    post(client, '/logout')

    signup(client)
    page = f'/tournament/{tid}'
    # doubles with named partner, mixed open, singles ignores partner
    post(client, f'{page}/register', {'category_id': cats['Doubles'], 'partner_name': '  Anna   Svensson '}, page=page)
    post(client, f'{page}/register', {'category_id': cats['Mixed Doubles'], 'partner_name': ''}, page=page)
    post(client, f'{page}/register', {'category_id': cats['Singles'], 'partner_name': 'ignored'}, page=page)
    my = client.get('/my').get_data(as_text=True)
    assert 'Anna Svensson' in my and 'Open to any partner' in my and 'ignored' not in my

    dup = post(client, f'{page}/register', {'category_id': cats['Doubles']}, page=page, follow_redirects=True)
    assert b'already registered' in dup.data

    # cancel one
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    rid = conn.execute('SELECT r.id FROM registrations r WHERE category_id = ?', (cats['Doubles'],)).fetchone()[0]
    conn.close()
    post(client, f'/registration/{rid}/cancel', page='/my')
    assert 'Anna Svensson' not in client.get('/my').get_data(as_text=True)


def test_registration_closed_after_deadline(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, name='Closed', reg=-1, cancel=-1, start=3, end=3)
    cats = category_ids(app, tid)
    post(client, '/logout')
    signup(client)
    r = post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']},
             page=f'/tournament/{tid}', follow_redirects=True)
    assert b'closed' in r.data.lower()
    assert b'Singles' not in client.get('/my').data


def test_cannot_cancel_after_cancellation_deadline(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, name='Locked', reg=5, cancel=3)
    cats = category_ids(app, tid)
    post(client, '/logout')
    signup(client)
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page=f'/tournament/{tid}')
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    conn.execute('UPDATE tournaments SET cancellation_deadline = ?', (iso(-1),))
    conn.commit()
    rid = conn.execute('SELECT id FROM registrations').fetchone()[0]
    conn.close()
    r = post(client, f'/registration/{rid}/cancel', page='/my', follow_redirects=True)
    assert b'deadline has passed' in r.data


def test_user_cannot_cancel_someone_elses_registration(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    cats = category_ids(app, tid)
    post(client, '/logout')
    signup(client, 'a@example.com', 'A')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page=f'/tournament/{tid}')
    post(client, '/logout')
    signup(client, 'b@example.com', 'B')
    assert post(client, '/registration/1/cancel', page='/my').status_code == 404


def test_excel_export(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, name='=Evil Cup')
    cats = category_ids(app, tid)
    post(client, '/logout')
    signup(client, 'x@example.com', '=HYPERLINK("http://evil")', age_group='Junior')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Doubles'], 'partner_name': 'Bob'},
         page=f'/tournament/{tid}')
    post(client, '/logout')
    login(client, *ADMIN)

    r = client.get(f'/admin/tournament/{tid}/export.xlsx')
    assert r.status_code == 200 and 'spreadsheetml' in r.mimetype
    ws = load_workbook(io.BytesIO(r.data))['Registrations']
    header = [c.value for c in ws[1]]
    row = dict(zip(header, [c.value for c in ws[2]]))
    assert row['Category'] == 'Doubles' and row['Partner'] == 'Bob' and row['Age group'] == 'Junior'
    assert 'Date of birth' not in header and row['Tournament type'] == 'Standard'
    assert row['Player'].startswith("'=") and row['Tournament'].startswith("'=")  # formula injection neutralised

    wb = load_workbook(io.BytesIO(client.get('/admin/export.xlsx').data))
    assert wb.sheetnames == ['Registrations', 'Users']
    assert 'Age group' in [c.value for c in wb['Users'][1]]


def test_admin_category_and_tournament_management(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    post(client, f'/admin/tournament/{tid}/categories', {'name': "Men's Singles", 'type': 'singles'},
         page=f'/admin/tournament/{tid}')
    assert "Men&#39;s Singles" in client.get(f'/admin/tournament/{tid}').get_data(as_text=True)
    cid = category_ids(app, tid)["Men's Singles"]
    post(client, f'/admin/category/{cid}/delete', page=f'/admin/tournament/{tid}')
    assert "Men's Singles" not in category_ids(app, tid)
    post(client, f'/admin/tournament/{tid}/edit', {
        'name': 'Renamed', 'start_date': iso(10), 'end_date': iso(11),
        'registration_deadline': iso(5), 'cancellation_deadline': iso(3)}, page=f'/admin/tournament/{tid}/edit')
    assert b'Renamed' in client.get(f'/admin/tournament/{tid}').data
    post(client, f'/admin/tournament/{tid}/delete', page=f'/admin/tournament/{tid}')
    assert client.get(f'/admin/tournament/{tid}').status_code == 404


# ---------------------------------------------------------------- new rules
def test_signup_has_junior_senior_and_no_dob(client):
    html = client.get('/register').get_data(as_text=True)
    assert 'name="dob"' not in html and 'Date of birth' not in html
    assert 'value="Junior"' in html and 'below 18' in html and 'value="Senior"' in html
    missing = post(client, '/register', {
        'name': 'N', 'email': 'n@example.com', 'phone': '0701234567', 'gender': 'Male',
        'password': 'password1', 'password2': 'password1'}, page='/register')
    assert missing.status_code == 200 and b'Junior or Senior' in missing.data
    assert signup(client, 'jr@example.com', 'Kid', age_group='Junior').status_code == 302
    import sqlite3
    conn = sqlite3.connect(client.application.config['DB_PATH'])
    assert conn.execute("SELECT age_group FROM users WHERE email='jr@example.com'").fetchone()[0] == 'Junior'
    conn.close()


def test_americano_never_asks_for_or_stores_partner(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, name='Americano Night', fmt='americano')
    assert b'Americano' in client.get(f'/admin/tournament/{tid}').data
    cats = category_ids(app, tid)
    post(client, '/logout')
    signup(client)
    page = client.get(f'/tournament/{tid}').get_data(as_text=True)
    assert 'name="partner_name"' not in page and 'partners are drawn' not in page and 'no partner needed' not in page
    # even a hand-crafted POST with a partner name must not store it
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Doubles'], 'partner_name': 'Sneaky'},
         page=f'/tournament/{tid}')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Mixed Doubles']}, page=f'/tournament/{tid}')
    my = client.get('/my').get_data(as_text=True)
    assert 'Sneaky' not in my and 'Americano (partner drawn)' in my
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    assert conn.execute("SELECT COUNT(*) FROM registrations WHERE partner_name != ''").fetchone()[0] == 0
    conn.close()


def test_standard_tournament_still_asks_for_partner(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, fmt='standard')
    post(client, '/logout')
    signup(client)
    assert 'name="partner_name"' in client.get(f'/tournament/{tid}').get_data(as_text=True)


def test_invalid_tournament_format_rejected(client):
    login(client, *ADMIN)
    r = post(client, '/admin/tournament/new', {
        'name': 'X', 'start_date': iso(10), 'end_date': iso(11), 'registration_deadline': iso(5),
        'cancellation_deadline': iso(3), 'format': 'knockout'}, page='/admin/tournament/new')
    assert r.status_code == 200 and b'valid tournament type' in r.data


def test_admin_can_edit_format(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    post(client, f'/admin/tournament/{tid}/edit', {
        'name': 'Spring Open', 'start_date': iso(10), 'end_date': iso(11), 'registration_deadline': iso(5),
        'cancellation_deadline': iso(3), 'format': 'americano'}, page=f'/admin/tournament/{tid}/edit')
    page = client.get(f'/admin/tournament/{tid}').get_data(as_text=True)
    assert 'Switch to Standard' in page and 'partners are drawn' in page


def test_admin_cannot_register_and_sees_no_register_buttons(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    cats = category_ids(app, tid)
    home = client.get('/').get_data(as_text=True)
    assert 'View &amp; register' not in home and 'Entries &amp; edit' in home
    assert 'My registrations' not in home and f'/admin/tournament/{tid}' in home
    r = client.get(f'/tournament/{tid}')                       # public page redirects admins to manage page
    assert r.status_code == 302 and r.headers['Location'].endswith(f'/admin/tournament/{tid}')
    assert client.get('/my').status_code == 302
    forbidden = post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page='/admin')
    assert forbidden.status_code == 403
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    assert conn.execute('SELECT COUNT(*) FROM registrations').fetchone()[0] == 0
    conn.close()


def test_normal_user_still_sees_view_and_register(app, client):
    login(client, *ADMIN)
    make_tournament(client)
    post(client, '/logout')
    home = client.get('/').get_data(as_text=True)
    assert 'View &amp; register' in home and 'Entries &amp; edit' not in home


def test_legacy_database_is_migrated(tmp_path):
    """A DB created by the first version (dob column, no age_group/format) keeps working."""
    import sqlite3
    path = tmp_path / 'tournaments.db'
    conn = sqlite3.connect(path)
    conn.executescript("""
        CREATE TABLE users (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE COLLATE NOCASE, phone TEXT NOT NULL, gender TEXT NOT NULL,
            dob TEXT NOT NULL, password_hash TEXT NOT NULL, is_admin INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL);
        CREATE TABLE tournaments (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
            start_date TEXT NOT NULL, end_date TEXT NOT NULL, registration_deadline TEXT NOT NULL,
            cancellation_deadline TEXT NOT NULL, created_at TEXT NOT NULL);
    """)
    junior_dob = date(date.today().year - 12, 1, 1).isoformat()
    senior_dob = date(date.today().year - 30, 1, 1).isoformat()
    for email, dob in (('kid@example.com', junior_dob), ('adult@example.com', senior_dob), ('bad@example.com', '')):
        conn.execute("INSERT INTO users (name,email,phone,gender,dob,password_hash,created_at) "
                     "VALUES ('n',?,'1','Male',?,'x','now')", (email, dob))
    conn.execute("INSERT INTO tournaments (name,start_date,end_date,registration_deadline,cancellation_deadline,"
                 "created_at) VALUES ('Old','2030-01-02','2030-01-03','2030-01-01','2030-01-01','now')")
    conn.commit()
    conn.close()

    for _ in range(2):   # second start must be a no-op
        app = create_app({'DATA_DIR': str(tmp_path), 'SECRET_KEY': 't',
                          'ADMIN_EMAIL': ADMIN[0], 'ADMIN_PASSWORD': ADMIN[1]})
    conn = sqlite3.connect(path)
    groups = dict(conn.execute('SELECT email, age_group FROM users').fetchall())
    assert groups['kid@example.com'] == 'Junior' and groups['adult@example.com'] == 'Senior'
    assert groups['bad@example.com'] == 'Senior' and groups[ADMIN[0]] == 'Senior'
    assert conn.execute("SELECT format FROM tournaments").fetchone()[0] == 'standard'
    conn.close()
    c = app.test_client()
    assert login(c, *ADMIN).status_code == 302 and c.get('/admin').status_code == 200
    assert signup(c.application.test_client(), 'new@example.com').status_code == 302  # insert into migrated table


def test_admin_can_switch_existing_tournament_to_americano_and_back(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client, name='Existing Cup')          # created as Standard
    cats = category_ids(app, tid)
    page = client.get(f'/admin/tournament/{tid}').get_data(as_text=True)
    assert 'Mark as Americano' in page and f'/admin/tournament/{tid}/format' in page
    assert 'Standard' in client.get('/admin').get_data(as_text=True)

    post(client, '/logout')
    signup(client)
    assert 'name="partner_name"' in client.get(f'/tournament/{tid}').get_data(as_text=True)
    post(client, '/logout')

    login(client, *ADMIN)                                        # flip an EXISTING tournament
    r = post(client, f'/admin/tournament/{tid}/format', {'format': 'americano'}, page=f'/admin/tournament/{tid}')
    assert r.status_code == 302
    page = client.get(f'/admin/tournament/{tid}').get_data(as_text=True)
    assert 'Switch to Standard' in page and 'Mark as Americano' not in page
    assert 'Americano' in client.get('/admin').get_data(as_text=True)

    post(client, '/logout')
    login(client, 'p1@example.com', 'password1')
    assert 'name="partner_name"' not in client.get(f'/tournament/{tid}').get_data(as_text=True)
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Doubles'], 'partner_name': 'X'},
         page=f'/tournament/{tid}')
    assert 'X' not in client.get('/my').get_data(as_text=True).split('Doubles')[-1].split('</tr>')[0]
    post(client, '/logout')

    login(client, *ADMIN)                                        # and back to Standard
    post(client, f'/admin/tournament/{tid}/format', {'format': 'standard'}, page=f'/admin/tournament/{tid}')
    assert 'Mark as Americano' in client.get(f'/admin/tournament/{tid}').get_data(as_text=True)


def test_format_endpoint_rejects_bad_value_and_non_admin(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    assert post(client, f'/admin/tournament/{tid}/format', {'format': 'knockout'},
                page=f'/admin/tournament/{tid}').status_code == 400
    post(client, '/logout')
    signup(client)
    assert post(client, f'/admin/tournament/{tid}/format', {'format': 'americano'}, page='/').status_code == 403


def test_registration_page_groups_singles_and_doubles(app, client):
    login(client, *ADMIN)
    tid = make_tournament(client)
    post(client, f'/admin/tournament/{tid}/categories', {'name': "Women's Singles", 'type': 'singles'},
         page=f'/admin/tournament/{tid}')
    post(client, '/logout')
    signup(client)
    html = client.get(f'/tournament/{tid}').get_data(as_text=True)
    i_singles, i_doubles = html.index('>Singles</h2>'), html.index('>Doubles</h2>')
    assert i_singles < i_doubles
    singles_block, doubles_block = html[i_singles:i_doubles], html[i_doubles:]
    assert "Women&#39;s Singles" in singles_block and 'Doubles' not in singles_block.replace('>Singles<', '')
    assert 'Mixed Doubles' in doubles_block and 'Singles' not in doubles_block
    assert singles_block.count('name="partner_name"') == 0       # singles never ask for a partner
    assert doubles_block.count('name="partner_name"') >= 2       # standard doubles/mixed do


# ------------------------------------------------- one entry per type per tournament
def _setup_two_of_each(app, client, name='Limits Cup'):
    login(client, *ADMIN)
    tid = make_tournament(client, name=name)
    for cname, ctype in (('Singles B', 'singles'), ('Doubles B', 'doubles'), ('Mixed B', 'mixed')):
        post(client, f'/admin/tournament/{tid}/categories', {'name': cname, 'type': ctype},
             page=f'/admin/tournament/{tid}')
    cats = category_ids(app, tid)
    post(client, '/logout')
    return tid, cats


def _count(app, email='p1@example.com'):
    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    n = conn.execute('SELECT COUNT(*) FROM registrations r JOIN users u ON u.id = r.user_id '
                     'WHERE u.email = ?', (email,)).fetchone()[0]
    conn.close()
    return n


def test_only_one_singles_category(app, client):
    tid, cats = _setup_two_of_each(app, client)
    signup(client)
    page = f'/tournament/{tid}'
    post(client, f'{page}/register', {'category_id': cats['Singles']}, page=page)
    r = post(client, f'{page}/register', {'category_id': cats['Singles B']}, page=page, follow_redirects=True)
    assert b'only enter one Singles' in r.data and b'Singles' in r.data
    assert _count(app) == 1


def test_only_one_doubles_and_one_mixed_category(app, client):
    tid, cats = _setup_two_of_each(app, client)
    signup(client)
    page = f'/tournament/{tid}'
    post(client, f'{page}/register', {'category_id': cats['Doubles']}, page=page)
    r = post(client, f'{page}/register', {'category_id': cats['Doubles B']}, page=page, follow_redirects=True)
    assert b'only enter one Doubles' in r.data
    post(client, f'{page}/register', {'category_id': cats['Mixed Doubles']}, page=page)
    r = post(client, f'{page}/register', {'category_id': cats['Mixed B']}, page=page, follow_redirects=True)
    assert b'only enter one Mixed' in r.data
    assert _count(app) == 2          # one doubles + one mixed


def test_one_of_each_type_is_allowed_together(app, client):
    tid, cats = _setup_two_of_each(app, client)
    signup(client)
    page = f'/tournament/{tid}'
    for name in ('Singles', 'Doubles', 'Mixed Doubles'):
        post(client, f'{page}/register', {'category_id': cats[name]}, page=page)
    assert _count(app) == 3


def test_limit_is_per_tournament_and_cancel_frees_the_slot(app, client):
    tid, cats = _setup_two_of_each(app, client)
    login(client, *ADMIN)
    tid2 = make_tournament(client, name='Other Cup')
    cats2 = category_ids(app, tid2)
    post(client, '/logout')
    signup(client)
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page=f'/tournament/{tid}')
    post(client, f'/tournament/{tid2}/register', {'category_id': cats2['Singles']}, page=f'/tournament/{tid2}')
    assert _count(app) == 2          # same type, different tournaments -> fine

    import sqlite3
    conn = sqlite3.connect(app.config['DB_PATH'])
    rid = conn.execute('SELECT id FROM registrations WHERE category_id = ?', (cats['Singles'],)).fetchone()[0]
    conn.close()
    post(client, f'/registration/{rid}/cancel', page='/my')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles B']}, page=f'/tournament/{tid}')
    assert _count(app) == 2          # switched to Singles B after cancelling


def test_limit_applies_to_each_user_separately(app, client):
    tid, cats = _setup_two_of_each(app, client)
    signup(client, 'a@example.com', 'A')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page=f'/tournament/{tid}')
    post(client, '/logout')
    signup(client, 'b@example.com', 'B')
    post(client, f'/tournament/{tid}/register', {'category_id': cats['Singles']}, page=f'/tournament/{tid}')
    assert _count(app, 'a@example.com') == 1 and _count(app, 'b@example.com') == 1


def test_page_shows_one_entry_per_type_state(app, client):
    tid, cats = _setup_two_of_each(app, client)
    signup(client)
    page = f'/tournament/{tid}'
    html = client.get(page).get_data(as_text=True)
    assert 'one Singles, one Doubles and one Mixed' in html and 'One entry per type' not in html
    post(client, f'{page}/register', {'category_id': cats['Singles']}, page=page)
    html = client.get(page).get_data(as_text=True)
    assert 'One entry per type' in html                      # the other singles row is locked
    # the other singles category offers no Register form any more
    assert html.count(f'name="category_id" value="{cats["Singles B"]}"') == 0
    assert html.count(f'name="category_id" value="{cats["Doubles B"]}"') == 1   # doubles still open
