import pandas as pd, requests, json, re, time, os, sys, urllib.parse
UA={'User-Agent':'BonneParole1925-map/0.1 (academic research script)'}
f=pd.read_excel(sys.argv[1],sheet_name='femmes')
out={}
def wd_p18(q):
    r=requests.get('https://www.wikidata.org/wiki/Special:EntityData/%s.json'%q,headers=UA,timeout=30).json()
    e=list(r['entities'].values())[0]
    c=e.get('claims',{})
    img=c.get('P18',[{}])[0].get('mainsnak',{}).get('datavalue',{}).get('value')
    lab=e.get('labels',{}).get('fr',{}).get('value')
    return img,lab
def wp_image(url):
    m=re.match(r'https?://(\w+)\.wikipedia\.org/wiki/(.+)',url)
    if not m: return None
    lang,t=m.groups(); t=urllib.parse.unquote(t)
    r=requests.get(f'https://{lang}.wikipedia.org/w/api.php',params={'action':'query','titles':t,'prop':'pageimages','piprop':'original|name','format':'json','redirects':1},headers=UA,timeout=30).json()
    for p in r['query']['pages'].values():
        if 'pageimage' in p: return p['pageimage']
    return None
for _,r in f.iterrows():
    rec={}
    if isinstance(r.wikidata,str):
        q=r.wikidata.rstrip('/').split('/')[-1]
        try: rec['p18'],rec['wd_label']=wd_p18(q)
        except Exception as e: rec['err']=str(e)
        time.sleep(0.2)
    for col in ['wikipedia_fr','wikipedia_en']:
        if not rec.get('p18') and isinstance(r[col],str):
            try:
                im=wp_image(r[col])
                if im: rec['wp_image']=im; rec['wp_src']=r[col]; break
            except Exception as e: rec['err2']=str(e)
            time.sleep(0.2)
    if rec: out[r.id]=rec
json.dump(out,open(sys.argv[2],'w'),ensure_ascii=False,indent=1)
print(sum(1 for v in out.values() if v.get('p18')), sum(1 for v in out.values() if v.get('wp_image')), len(out))
