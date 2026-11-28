#!/usr/bin/env python3
import json, re, struct
from pathlib import Path
root=Path(__file__).resolve().parents[1]
manifest=json.loads((root/'.codebuddy-plugin/plugin.json').read_text(encoding='utf-8'))
assert manifest['expertType']=='agent'
assert manifest['displayName']['zh']=='学术研究与论文规范排版专家'
assert manifest['displayName']['en']=='Academic Research & Thesis Formatting Specialist'
assert manifest['profession']['zh']=='论文助手专业版'
assert manifest['profession']['en']=='Professional Thesis Assistant'
assert manifest['name']=='thesis-assistant'
assert manifest['version']=='1.0.2'
assert manifest['plugin']==manifest['name']
assert manifest['agentName']=='thesis-assistant'
agent_path=root/'agents'/f"{manifest['agentName']}.md"
assert agent_path.is_file()
agent=agent_path.read_text(encoding='utf-8')
front=agent.split('---',2)[1]
assert re.search(r'^name:\s*thesis-assistant\s*$',front,re.M)
assert len(manifest['tags'])==3
assert len(manifest['quickPrompts'])==3
assert manifest['defaultInitPrompt']['zh']==manifest['quickPrompts'][0]['zh']
assert 40<=len(manifest['displayDescription']['zh'])<=50
assert manifest['categoryId']=='15-Education'
for rel in manifest['skills']:
    p=root/rel.replace('./','')/'SKILL.md'
    assert p.is_file(), rel
    text=p.read_text(encoding='utf-8')
    fm=text.split('---',2)[1]
    name=re.search(r'^name:\s*(\S+)\s*$',fm,re.M).group(1)
    assert name==p.parent.name, (name,p.parent.name)
    assert re.search(r'^display_name:',fm,re.M)
    assert re.search(r'^display_name_en:',fm,re.M)
    assert re.search(r'^version:',fm,re.M)
    assert len(re.findall(r'^  - ',fm,re.M))>=6
def png_info(path):
    raw=path.read_bytes()
    assert raw[:8]==b'\x89PNG\r\n\x1a\n'
    width=struct.unpack('>I',raw[16:20])[0]; height=struct.unpack('>I',raw[20:24])[0]
    bit_depth=raw[24]; color_type=raw[25]
    return width,height,bit_depth,color_type,len(raw)
avatar_info=png_info(root/'avatars/expert.png')
icon_info=png_info(root/'icon.png')
assert avatar_info[:2]==(512,512) and avatar_info[4]<=500*1024
assert icon_info[:2]==(512,512) and icon_info[4]<=100*1024
assert icon_info[3] in (3,4,6), icon_info
assert avatar_info[3] in (3,4,6), avatar_info
print('manifest and skill metadata: PASS')
print('zh description chars:',len(manifest['displayDescription']['zh']))
print('avatar info:',avatar_info)
print('icon info:',icon_info)
print('skills:',len(manifest['skills']))
