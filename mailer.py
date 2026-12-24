import urllib.request,re,time,html
U={"User-Agent":"canada-job-mailer (personal job search)"}
B="https://www.jobbank.gc.ca/jobsearch/"
def get(u):
    try:
        with urllib.request.urlopen(urllib.request.Request(u,headers=U),timeout=40) as r: return r.status,r.read().decode("utf8","replace")
    except Exception as e: return str(e),""
for q in ["feed/jobSearchRSSfeed?fage=30&searchstring=business+analyst&sort=D&rows=100","feed/jobSearchRSSfeed?searchstring=business+analyst","feed/jobSearchRSSfeed?fage=30&term=business+analyst&fn21=41402&sort=D&rows=100"]:
    c,t=get(B+q); es=re.findall(r"<entry.*?</entry>",t,re.S)
    print("##",q,c,len(es),[html.unescape(re.search(r"<title[^>]*>(.*?)</title>",e,re.S)[1]).strip()[:40] for e in es[:8]]); time.sleep(5)
c,t=get(B+"jobsearch?searchstring=business+analyst&sort=D&fage=30")
print("## page",c,len(t)); print("feeds",[html.unescape(x)[:600] for x in re.findall(r'href="([^"]*RSSfeed[^"]*)"',t)])
print("arts",len(re.findall("<article",t))); m=re.search(r"<article.*?</article>",t,re.S); print(m[0][:3000] if m else t[:800])
