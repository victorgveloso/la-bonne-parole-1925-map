import numpy as np, json
S=8058/4000
G=[ # name, x4000, y4000, lat, lon
("Hôtel-Dieu",2018,1592,45.5141,-73.5781),
("Monument-National",1870,2030,45.50901,-73.56238),
("Réservoir McTavish",1720,1545,45.5063,-73.5829),
("Mount Royal Club",1583,1583,45.50106,-73.57774),
("Art Gallery",1470,1552,45.49881,-73.58017),
("Grey Nunnery",1240,1630,45.4935,-73.57687),
("Windsor Station",1375,1870,45.49708,-73.56807),
("St James Cathedral",1480,1852,45.49942,-73.56885),
("Collège de Montréal",1265,1395,45.49404,-73.58591),
("CND Convent",1075,1310,45.48939,-73.58828),
("Sourdes-Muettes",2280,1780,45.51906,-73.57106),
("Civic Library",2462,1928,45.52269,-73.56522),
("Court House",1820,2235,45.50796,-73.55497),
("Notre-Dame",1693,2203,45.50444,-73.55599),
("Bonsecours Market",1870,2292,45.50895,-73.55153),
("Viger",2020,2292,45.51254,-73.55319),
("LF SW",2375,1908,45.521366,-73.565578),
("LF SE",2598,1950,45.52795,-73.563935),
("LF NE",2738,1823,45.530535,-73.569476),
("LF NW",2508,1675,45.526384,-73.573465),
]
lat0=45.51; k=np.cos(np.radians(lat0))
X=np.array([[g[1],g[2],1] for g in G],float)
E=np.array([[(g[4]+73.57)*111320*k,(g[3]-lat0)*110574] for g in G])
for order in [1,2]:
    if order==2:
        X2=np.array([[x,y,1,x*x,x*y,y*y] for x,y,_ in X])
    else: X2=X
    coef,*_=np.linalg.lstsq(X2,E,rcond=None)
    res=X2@coef-E
    d=np.hypot(*res.T)
    print('order',order,'rms m',round(np.sqrt((d**2).mean())),'max',round(d.max()))
    for g,dd in zip(G,d): print('   ',g[0],round(dd))
json.dump([{"name":g[0],"x":round(g[1]*S),"y":round(g[2]*S),"lat":g[3],"lon":g[4]} for g in G],open(__import__('os').path.join(__import__('os').path.dirname(__file__),'gcps.json'),'w'),ensure_ascii=False,indent=0)
