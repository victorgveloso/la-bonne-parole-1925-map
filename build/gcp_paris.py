import numpy as np, json
S=17311/4000
G=[("Arc de Triomphe",1169,1068,48.87378,2.29504),
("Porte Maillot",938,952,48.87814,2.28268),
("Place de l'Alma",1332,1333,48.86437,2.30134),
("Trocadéro",1036,1386,48.86295,2.28766),
("Concorde",1737,1346,48.86554,2.32116),
("Madeleine",1810,1177,48.87005,2.32447),
("Dôme des Invalides",1557,1679,48.85509,2.31259),
("Châtelet",2279,1589,48.85770,2.34703),
("Hôtel de Ville",2361,1638,48.85636,2.35225),
("Notre-Dame",2348,1744,48.85296,2.34991),
("Bassin du Luxembourg",2088,1931,48.84695,2.33717),
("Nation",3317,1869,48.84835,2.39586),
("République",2621,1257,48.86746,2.36387),
("Bastille",2763,1723,48.85321,2.36914),
("Place des Vosges",2692,1648,48.85561,2.36549),
("Pigalle",2091,791,48.88219,2.33745),
("Place Blanche",1976,740,48.88371,2.33265),
("Barbès",2342,742,48.88370,2.34960),
("Place de Clichy",1867,738,48.88330,2.32750),
("Denfert-Rochereau",1976,2341,48.83400,2.33236),
("Place d'Italie",2478,2443,48.83118,2.35567),
("Porte d'Orléans",1842,2688,48.82340,2.32580),
]
lat0=48.86; k=np.cos(np.radians(lat0))
X=np.array([[g[1],g[2],1] for g in G],float)
E=np.array([[(g[4]-2.34)*111320*k,(g[3]-lat0)*110574] for g in G])
coef,*_=np.linalg.lstsq(X,E,rcond=None); d=np.hypot(*(X@coef-E).T)
print('rms',round(np.sqrt((d**2).mean())),'max',round(d.max()))
for g,dd in zip(G,d): print('  ',g[0],round(dd))
a,b=coef[0],coef[1]; print('m per px(4000)',np.hypot(*a),np.hypot(*b),'rot deg',np.degrees(np.arctan2(a[1],a[0])))
json.dump([{"name":g[0],"x":round(g[1]*S),"y":round(g[2]*S),"lat":g[3],"lon":g[4]} for g in G],open(__import__('os').path.join(__import__('os').path.dirname(__file__),'gcps_paris.json'),'w'),ensure_ascii=False,indent=0)
