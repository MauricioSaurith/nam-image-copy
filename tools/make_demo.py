"""Genera los 3 archivos de demostración (FW26, enero-julio 2026) con las mismas
columnas que las descargas reales. Todos los valores son inventados.

Uso: python3 tools/make_demo.py <carpeta con SSR/Cataligent/Inventory originales simulados>
"""
import datetime as dt
import random
import string
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from xlsx_io import read_first_sheet, write_xlsx  # noqa: E402

random.seed(26)
SRC = Path(sys.argv[1])
OUT = Path(__file__).resolve().parent.parent / 'demo'
N_SSR = 3000

CATS = ['Running', 'Football', 'Training', 'Lifestyle']
CAT_W = [0.30, 0.22, 0.20, 0.28]
LOCS = ['Studio IDY', 'STRB', 'External', '3P']
LOC_W = [0.42, 0.28, 0.18, 0.12]
SPORT = {'Running': ['Running', 'Trail Running'], 'Football': ['Soccer'], 'Training': ['Training', 'Yoga', 'Gym'],
         'Lifestyle': ['Lifestyle', 'Skateboarding']}
ACTIVITY = {'Running': ['Road Running', 'Trail', 'Race'], 'Football': ['Match', 'Fan Wear', 'Goalkeeper'],
            'Training': ['HIIT', 'Strength', 'Studio'], 'Lifestyle': ['Casual', 'Streetwear', 'Retro']}
LABEL = {'Running': 'Performance', 'Football': 'Performance', 'Training': 'Performance', 'Lifestyle': 'Sportswear'}
CAMPAIGN = {'Running': ['FW26 Run Club', 'FW26 Marathon Pack', 'FW26 Trail Series'],
            'Football': ['FW26 Club Kits', 'FW26 Boot Pack', 'FW26 National Teams'],
            'Training': ['FW26 New Year Training', 'FW26 Studio Collection'],
            'Lifestyle': ['FW26 Retro Drop', 'FW26 Holiday Gifting', 'FW26 Spring Refresh']}
PRODUCT = {'Running': ['Ultra Run Shoes', 'Tempo Running Tee', 'Race Shorts', 'Trail Jacket', 'Running Cap', 'Pace Tights'],
           'Football': ['Club Home Jersey', 'Club Away Jersey', 'Firm Ground Boots', 'Training Ball', 'Goalkeeper Gloves', 'Shin Guards'],
           'Training': ['Studio Leggings', 'Power Hoodie', 'Training Tank', 'Gym Shorts', 'Medium Support Bra', 'Yoga Mat'],
           'Lifestyle': ['Court Classic Shoes', 'Retro Track Jacket', 'Essentials Crew', 'Canvas Backpack', 'Fleece Joggers', 'Bucket Hat']}
COLORS = ['Core Black / Cloud White', 'Cloud White / Grey Two', 'Collegiate Navy / White', 'Solar Red / Black',
          'Pulse Lime / Carbon', 'Wonder Beige / Earth Brown', 'Lucid Blue / Silver']
DIVISION = {'Shoes': 'Footwear', 'Boots': 'Footwear', 'Mat': 'Accessories', 'Cap': 'Accessories', 'Ball': 'Accessories',
            'Gloves': 'Accessories', 'Guards': 'Accessories', 'Backpack': 'Accessories', 'Hat': 'Accessories'}
GENDERS = ['Men', 'Women', 'Unisex', 'Kids']


def division(name):
    return next((v for k, v in DIVISION.items() if name.endswith(k)), 'Apparel')


def new_id(used):
    while True:
        a = random.choice(string.ascii_uppercase) + random.choice(string.ascii_uppercase) + f'{random.randint(0, 9999):04d}'
        if a not in used:
            used.add(a)
            return a


def drop_date():
    """Lanzamientos FW26: jueves entre el 8 de enero y el 30 de julio de 2026, más algunos días 1."""
    if random.random() < 0.15:
        return dt.date(2026, random.randint(1, 7), 1)
    first = dt.date(2026, 1, 8)
    return first + dt.timedelta(weeks=random.randint(0, 29))


def ts(d):
    return d.strftime('%Y-%m-%d 00:00:00') if d else None


def dtm(d):
    return dt.datetime(d.year, d.month, d.day) if d else None


def main():
    _, ssr = read_first_sheet((SRC / 'SSR.xlsx').read_bytes())
    _, cat = read_first_sheet((SRC / 'Cataligent.xlsx').read_bytes())
    _, inv = read_first_sheet((SRC / 'Inventory.xlsx').read_bytes())
    sh, ch, ih = ssr[0], cat[1], inv[0]
    S = {h.strip(): i for i, h in reversed(list(enumerate(sh))) if h}
    C = {h.strip(): i for i, h in reversed(list(enumerate(ch))) if h}
    used = set()

    # ------------------------------------------------------------- SSR
    articles = []
    out_ssr = []
    for k in range(N_SSR):
        base = list(ssr[1 + k % (len(ssr) - 1)]) + [None] * len(sh)
        r = base[:len(sh)]
        category = random.choices(CATS, CAT_W)[0]
        name = random.choice(PRODUCT[category])
        aid = articles[random.randrange(len(articles))]['id'] if articles and random.random() < 0.004 else new_id(used)
        online = drop_date()
        a = {'id': aid, 'cat': category, 'name': name, 'online': online}
        articles.append(a)

        def put(col, v):
            if col in S:
                r[S[col]] = v
        put('Order', k + 1)
        put('Report Season', 'FW26')
        put('New articles', random.choice(['Yes', 'Yes', 'No']))
        put('Product Manager', f'PM {category} {random.randint(1, 3)}')
        put('<ID>', aid)
        put('<Name>', name.upper())
        put('SPM - Model Number', f'M{random.randint(10000, 99999)}')
        put('SPM - Product Division', division(name))
        put('SPM - Key Category', category)
        put('SPM - Sports Category', category)
        put('SPM - RMH Category', category)
        put('SPM - Gender', random.choice(GENDERS))
        put('SPM - Business Unit', LABEL[category])
        put('PIM - Sport', random.choice(SPORT[category]))
        put('PIM - Activity', random.choice(ACTIVITY[category]))
        put('PIM - Label', LABEL[category] if random.random() < 0.9 else 'Originals')
        put('PIM - Online From', ts(online))
        put('PIM - Preview From (Coming Soon)', ts(online - dt.timedelta(days=14)) if random.random() < 0.25 else None)
        put('PIM - Online To', ts(online + dt.timedelta(days=random.choice([180, 270, 365]))))
        put('SPM - Hard Launch Date', ts(online) if random.random() < 0.2 else None)
        put('SPM - Retail Intro Date', ts(online))
        put('PIM - Campaign (FreeText)', random.choice(CAMPAIGN[category]) if random.random() < 0.75 else None)
        put('B2C Product Name', name if random.random() < 0.92 else None)
        put('B2C Copy Short', f'{name} built for {category.lower()}.' if random.random() < 0.62 else None)
        put('DAD -PrimaryProductImage (Link to Cloud)',
            f'https://example.invalid/images/{aid}.jpg' if random.random() < 0.55 else None)
        put('Nova - Image Completed', 'Yes' if random.random() < 0.2 else 'No')
        put('SPM - Image Launch Date (Confidentiality)', ts(online - dt.timedelta(days=3)) if random.random() < 0.15 else None)
        out_ssr.append(r)

    # ------------------------------------------------------------- Inventory
    others = []
    for _ in range(6000):
        category = random.choices(CATS, CAT_W)[0]
        others.append({'id': new_id(used), 'cat': category, 'name': random.choice(PRODUCT[category]), 'online': drop_date()})
    inv_items = []
    seen = set()
    for a in articles:
        if a['id'] in seen:
            continue
        seen.add(a['id'])
        u = random.random()
        if u < 0.14:
            continue                        # no aparece en Inventory  → Not Bought
        qty = 0 if u < 0.22 else None       # aparece con 0           → Not Bought
        inv_items.append((a, qty))
    inv_items += [(o, None if random.random() < 0.85 else 0) for o in others]
    rows_inv = [[None, 'Totales', None, 0, 0, 0, 0, 0]]
    grand = [0] * 5
    for category in CATS:
        sub = [0] * 5
        for a, qty in [x for x in inv_items if x[0]['cat'] == category]:
            if qty == 0:
                q = [0, 0, 0, 0, 0]
            else:
                on = random.choice([0, 0, random.randint(5, 2500)])
                inb = random.randint(0, 3000) if on == 0 else random.choice([0, random.randint(0, 800)])
                fac = int(inb * random.random())
                q = [on, inb, fac, inb - fac, int(on * random.uniform(0.6, 1))]
                if sum(q) == 0:
                    q[1] = random.randint(50, 900)
            sub = [x + y for x, y in zip(sub, q)]
            rows_inv.append([None, f"{a['id']} | {a['name'].upper()}", f'https://example.invalid/thumb/{a["id"]}', *q])
        rows_inv.append([category, None, None, *sub])
        grand = [x + y for x, y in zip(grand, sub)]
    rows_inv[0][3:] = grand

    # ------------------------------------------------------------- Cataligent
    bought = []
    for a, qty in inv_items:
        if qty != 0:
            bought.append(a)
    ssr_objs = {id(a) for a in articles}
    ssr_bought = [a for a in bought if id(a) in ssr_objs]
    in_cat = [a for a in ssr_bought if random.random() < 0.84] + random.sample([o for o in others], 1500)
    in_cat += random.sample(in_cat, 10)  # órdenes repetidas
    random.shuffle(in_cat)
    junk = list(cat[0])
    out_cat = [junk]
    for n, a in enumerate(in_cat):
        base = list(cat[2 + n % (len(cat) - 2)]) + [None] * len(ch)
        r = base[:len(ch)]
        o = a['online']

        def put(col, v):
            if col in C:
                r[C[col]] = v
        rid = o if random.random() < 0.75 else o + dt.timedelta(days=random.choice([-28, -21, -14, -7, 7, 14, 21, 28]))
        u = random.random()
        if u < 0.08:
            img_due = None
        elif u < 0.20:
            img_due = o - dt.timedelta(days=random.randint(1, 6))       # Risk Due Date
        else:
            img_due = o - dt.timedelta(days=random.randint(7, 45))
        copy_due = None if random.random() < 0.05 else (img_due or o - dt.timedelta(days=20)) + dt.timedelta(days=random.randint(0, 8))
        put('ActId', 3000000 + n)
        put('Link', f'https://example.invalid/cataligent/{3000000 + n}')
        put('Article ID', a['id'])
        put('Working No.', f'W{random.randint(10000000, 99999999)}')
        put('Model Number', f'M{random.randint(10000, 99999)}')
        put('Model Name', a['name'])
        put('Colorway', random.choice(COLORS))
        put('Model Status', 'Active')
        put('Article Status', random.choice(['Active', 'Active', 'Active', 'Carry Over']))
        put('Range', 'In Range')
        put('Season', 'FW26')
        put('Brand', LABEL[a['cat']])
        put('Sports Category', a['cat'])
        put('Product Division', division(a['name']))
        put('Gender', random.choice(GENDERS))
        put('Production Cancelled', 'No')
        put('Order Cancelled', 'No')
        put('Order Date', dtm(o - dt.timedelta(days=random.randint(120, 200))))
        put('Production RID', dtm(rid - dt.timedelta(days=random.randint(0, 14))))
        put('Order Type', random.choice(['Standard', 'Standard', 'Standard', 'Rush']))
        put('Image Due Date', dtm(img_due))
        put('RID', dtm(rid))
        put('GTM Retail Intro Date', dtm(o))
        put('Hard Launch Date (HLD)', dtm(o) if random.random() < 0.2 else None)
        put('Important Article', 'Yes' if random.random() < 0.15 else 'No')
        put('Production Location', random.choices(LOCS, LOC_W)[0])
        put('Product Receipt Status', random.choices(['Received', 'In Transit', 'Pending', 'Not Received'], [0.45, 0.2, 0.25, 0.1])[0])
        put('Product Receipt Status Date', dtm(o - dt.timedelta(days=random.randint(30, 60))))
        put('Image Launch Date', dtm(o - dt.timedelta(days=3)) if random.random() < 0.3 else None)
        put('Image Completion', random.choice(['Complete', 'Partial', 'Not Started']))
        put('US Copy Status', random.choices(['Done', 'In Progress', 'Not Started'], [0.5, 0.3, 0.2])[0])
        put('UK Copy Status', random.choices(['Done', 'In Progress', 'Not Started'], [0.5, 0.3, 0.2])[0])
        put('US Copy Due Date', dtm(copy_due))
        put('UK Copy Due Date', dtm(copy_due))
        put('Translation Due Date', dtm(copy_due + dt.timedelta(days=5)) if copy_due else None)
        put('Retail Exit Date', dtm(o + dt.timedelta(days=365)))
        out_cat.append(r)

    OUT.mkdir(exist_ok=True)
    (OUT / 'SSR.xlsx').write_bytes(write_xlsx([str(h or '') for h in sh], out_ssr, 'Sheet1'))
    hdr_junk = [str(x or '') for x in out_cat[0]] + [''] * (len(ch) - len(out_cat[0]))
    body = [[(x if x is not None else None) for x in ch]] + out_cat[1:]
    (OUT / 'Cataligent.xlsx').write_bytes(write_xlsx(hdr_junk[:len(ch)], body, 'Source'))
    (OUT / 'Inventory.xlsx').write_bytes(write_xlsx([str(h or '') for h in ih], rows_inv, 'Export'))
    print('SSR', len(out_ssr), '| Cataligent', len(out_cat) - 1, '| Inventory', len(rows_inv))


if __name__ == '__main__':
    main()
