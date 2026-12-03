# -*- coding: utf-8 -*-
"""从语料回归结果生成 rules/observed.json：律所自身模板中 >=2 份同值出现的格式设置。"""
import io, json, collections

fmt_rules = ('FONT-BODY', 'SIZE-BODY', 'LINE-BODY', 'SIZE-TITLE', 'FONT-TITLE',
             'INDENT-BODY', 'PAGE-MARGIN-LR')

rs = json.load(io.open('.work/corpus.json', encoding='utf-8'))
cnt = collections.Counter()
for r in rs:
    for i in r['issues']:
        if i['rule_id'] in fmt_rules:
            cnt[(r['family'], i['rule_id'], i['actual'])] += 1

obs = {}
for (fam, rid, act), n in sorted(cnt.items(), key=lambda kv: -kv[1]):
    if n < 2:
        continue
    obs.setdefault(fam, {}).setdefault(rid, {})[act] = n

json.dump(obs, io.open('rules/observed.json', 'w', encoding='utf-8'),
          ensure_ascii=False, indent=1)
for fam, d in obs.items():
    for rid, vals in d.items():
        print(fam, rid, vals)
