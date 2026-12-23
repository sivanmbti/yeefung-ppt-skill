import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from copy_review import inspect
ok=['Hello, world. Welcome to our company.','The event (IAAPA Expo) was a success.','He said, “The design looks great.”','It’s the company’s new branding.','A state-of-the-art, eco-friendly system.','July 1–3, 9:00 AM–5:00 PM','The result was—in a word—extraordinary.','The trackless dark ride became a major focus.','We work with Disney and Universal Studios.','Procter & Gamble','AT&T','YF-AGV-5200','梳齿型停车 AGV 机器人','第 38 页','导航精度（mm）','2024.05.11','2.5','3 m/s','±5 mm','48 V','360°','Visit https://example.com/a?foo=1&bar=2','Email user@example.com.','2026-12-16']
titles=['Enchantmatic Shines at IAAPA Asian Expo','The Art of Immersion: How to Engineer Wonder']
bad=[('Hello ,world.Welcome to our company.','before'),('Hello,world.','after'),('The event( IAAPA Expo )was a success.','en-parens'),('He said, "The design looks great".','quotes'),('He said, “Great”.','quote-stop'),("It's the company's new branding.",'apostrophe'),('July 1-3','range'),('9:00 AM-5:00 PM','range'),('The result was -- great.','dash'),('We work with Disney & Universal Studios.','and'),('the ride starts.','sentence-case'),('第38页','mixed-space'),('精度(mm)','zh-parens'),('停车AGV机器人','mixed-space'),('This Is A Full Sentence.','proper-name')]
for v in ok:assert not inspect(v),(v,inspect(v))
for v in titles:assert not inspect(v,'title'),v
for v,k in bad:assert k in [a['rule'] for a in inspect(v)],(v,inspect(v))
for r in ['title','subtitle']:assert inspect('the Art Of immersion',r)
assert not inspect('Research & Development',names=['Research & Development'])
print('passed',len(ok)+len(titles)+len(bad)+3)

for role in ('lead','label','title'):
 assert any(x['rule']=='display-stop' for x in inspect('采用激光导航，辅以磁钉导航。',role))
for role,v in [('body','采用激光导航，辅以磁钉导航。'),('lead','采用激光导航，辅以磁钉导航'),('lead','配备激光防撞传感器及急停按钮'),('lead','It works.'),('source','原文。')]:
 assert not inspect(v,role)
print('标点角色 8 项通过')
