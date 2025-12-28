import json
import os

DATA_FILE = 'data.json'
EXPORT_FILE = os.path.join('exports', 'export_latest.json')
ADMINS = [8133757512, 522637522]

if not os.path.exists(EXPORT_FILE):
    print('Export file not found:', EXPORT_FILE)
    raise SystemExit(1)

with open(EXPORT_FILE, 'r', encoding='utf-8') as f:
    exported = json.load(f)

if not os.path.exists(DATA_FILE):
    print('Data file not found:', DATA_FILE)
    raise SystemExit(1)

with open(DATA_FILE, 'r', encoding='utf-8') as f:
    data = json.load(f)

msgs = data.get('messages', [])
next_id = data.get('next_message_id', 1)
restored = 0
seen_ids = set(m.get('id') for m in msgs if m.get('id'))

for item in exported:
    t = item.get('type')
    uid = item.get('user_id')
    # skip admin-origin messages
    if uid in ADMINS:
        continue
    # consider only message-like types
    if t in ('запрос', 'предложение', 'регистрация', 'user_reply', 'user_message'):
        # create message object similar to bot's structure
        if item.get('msg_id') and item.get('msg_id') in seen_ids:
            continue
        msg = {
            'id': next_id,
            'from_id': uid,
            'from_username': item.get('username'),
            'tag': t if t in ('запрос', 'предложение', 'регистрация') else 'сообщение_специалисту',
            'text': item.get('text') or item.get('msg','') or '',
            'ts': item.get('ts') or '',
        }
        msgs.append(msg)
        seen_ids.add(next_id)
        next_id += 1
        restored += 1

if restored:
    data['messages'] = msgs
    data['next_message_id'] = next_id
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f'Restored {restored} messages into {DATA_FILE}')
else:
    print('No messages restored (none found or all were admin-origin)')
