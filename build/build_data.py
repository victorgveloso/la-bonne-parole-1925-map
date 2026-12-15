# -*- coding: utf-8 -*-
"""Build data.js for the 1925 La Bonne Parole women map.
usage: python build_data.py femmes.xlsx portraits.json outdir
"""
import sys, json, re, os, time, html
import pandas as pd, requests

XLSX, PORTRAITS, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
UA = {'User-Agent': 'BonneParole1925-map/0.1 (academic research script)'}

# ---------------------------------------------------------------- sites (1925)
# prec: adresse | carrefour | approx | edifice | paroisse | quartier | ville | region
S = {}
def site(key, nom, lat, lon, prec, about, groupe='montreal'):
    S[key] = dict(key=key, nom=nom, lat=lat, lon=lon, prec=prec, about=about, groupe=groupe)

site('fnsjb', "Maison de la Fédération nationale Saint-Jean-Baptiste — 443, rue Sherbrooke Est, coin Saint-André",
     45.519998, -73.566061, 'carrefour',
     "Siège social de la FNSJB à partir de mai 1925. Jusqu'en avril, la revue donne pour adresse « Chambre 3, Monument National, boulevard Saint-Laurent ». "
     "En mars, la revue justifie le choix de la rue Sherbrooke, « artère centrale » bordée d'institutions, près des tramways Saint-Denis et Amherst. "
     "La maison, dont les réparations et la grande salle sont payées par des membres, est bénite à l'automne et peut recevoir quelques pensionnaires. "
     "Le numéro 443 suit la numérotation de 1925 ; l'angle Saint-André, donné par la revue, fixe l'emplacement.")
site('monument', "Monument-National, boulevard Saint-Laurent (chambre 3)", 45.50901, -73.56238, 'edifice',
     "Secrétariat de la FNSJB et de La Bonne Parole de janvier à avril 1925, avant le déménagement rue Sherbrooke. "
     "Les assemblées de déléguées s'y tiennent encore au début de l'année.")
site('hochelaga', "École Saint-Joseph, rue Hudon — Hochelaga", 45.540388, -73.539868, 'rue',
     "Hochelaga, quartier ouvrier de l'est annexé à Montréal en 1883, vit au rythme des filatures et des usines. "
     "La section paroissiale de la FNSJB et la section des Employées de manufactures y tiennent leurs assemblées. "
     "Les cours du soir (chapeaux, couture, langues) se donnent à l'école Saint-Joseph, rue Hudon.")
site('maisonneuve', "Maison des œuvres paroissiales du Très-Saint-Nom-de-Jésus — Maisonneuve", 45.550302, -73.537333, 'paroisse',
     "Maisonneuve, ancienne « cité industrielle » annexée à Montréal en 1918. "
     "La paroisse du Très-Saint-Nom-de-Jésus est fédérée à la FNSJB, et l'Association des Ouvrières y donne des cours de coupe, de couture et d'élocution.")
site('aird', "2, avenue Aird — Maisonneuve", 45.5535, -73.5317, 'approx',
     "Adresse dactylographiée sur l'étiquette d'abonnement de l'exemplaire numérisé. Le numéro 2 situe la maison au bas de l'avenue Aird, près de la rue Sainte-Catherine.")
site('stjbls', "Paroisse Saint-Jean-Baptiste-de-la-Salle", 45.552417, -73.546178, 'paroisse',
     "Paroisse de l'est fédérée à la FNSJB, où se donnent des cours ménagers et de modes.")
site('stehelene', "Salle paroissiale Sainte-Hélène, rue Saint-Maurice", 45.499059, -73.559774, 'rue',
     "Paroisse ouvrière du sud-ouest du centre, entre le port et le canal Lachine, fédérée à la FNSJB. "
     "L'école Sainte-Hélène y accueille les cours de l'Association des Ouvrières.")
site('ststanislas', "Paroisse Saint-Stanislas-de-Kostka — Plateau Mont-Royal", 45.532676, -73.581057, 'paroisse',
     "Paroisse du Plateau fédérée à la FNSJB, qui porte aussi un patronage de jeunes filles.")
site('stpierre', "Paroisse Saint-Pierre-Apôtre (école Garneau)", 45.518678, -73.552917, 'paroisse',
     "Paroisse du faubourg Québec, à l'est du centre, fédérée à la FNSJB. Les cours de cuisine s'y donnent à l'école Garneau.")
site('pstcharles', "Pointe-Saint-Charles", 45.481545, -73.565518, 'quartier',
     "Quartier ouvrier entre le canal Lachine et les ateliers du Grand Tronc. Une nouvelle section y est organisée à l'automne 1925.")
site('cotestpaul', "Côte-Saint-Paul", 45.462538, -73.589217, 'quartier',
     "Quartier ouvrier sur le canal Lachine. L'Académie Marguerite-Bourgeoys y accueille des cours de l'Association des Ouvrières.")
site('sthenri', "Saint-Henri", 45.477394, -73.586378, 'quartier',
     "Quartier industriel du canal Lachine. L'Académie Saint-Henri, au 65, rue du Collège, y accueille des cours.")
site('stlambert', "Saint-Lambert", 45.501620, -73.510298, 'ville',
     "Ville de la rive sud reliée par le pont Victoria. Sa section paroissiale est fédérée à la FNSJB.")
site('stejustine', "Hôpital Sainte-Justine, rue Saint-Denis (angle Bellechasse)", 45.5299, -73.5983, 'approx',
     "Hôpital pour enfants fondé en 1907 par Justine Lacoste-Beaubien. Il est installé de 1914 à 1957 rue Saint-Denis, près de Bellechasse. "
     "Ses dames patronnesses sont fédérées à la FNSJB.")
site('hoteldieu', "Hôtel-Dieu de Montréal, avenue des Pins", 45.5141, -73.5781, 'edifice',
     "Hôpital fondé en 1642 par Jeanne Mance rue Saint-Paul, établi depuis 1861 au pied du mont Royal, avenue des Pins. "
     "C'est le bâtiment que connaissent les lectrices de 1925.")
site('sourdes', "Institut des Sourdes-Muettes, rue Saint-Denis", 45.519062, -73.571059, 'edifice',
     "Institution des Sœurs de la Providence pour les jeunes filles sourdes. Ses dames patronnesses sont fédérées à la FNSJB.")
site('youville', "Crèche d'Youville — maison mère des Sœurs Grises, rue Guy (emplacement présumé)", 45.4935, -73.576873, 'approx',
     "Les Sœurs Grises recueillent les enfants trouvés de Montréal depuis le XVIIIe siècle. "
     "Le texte de juin 1925 décrit une visite de la crèche. Elle est placée ici à la maison mère, emplacement à vérifier.")
site('croix', "Croix du mont Royal", 45.508839, -73.587902, 'edifice',
     "Croix lumineuse inaugurée le 24 décembre 1924 au sommet du mont Royal, et nouveauté du paysage montréalais en 1925.")
site('villemarie', "Ville-Marie (Vieux-Montréal), Place Royale", 45.503243, -73.554311, 'quartier',
     "Berceau de Montréal (1642). En 1925, c'est le quartier des affaires et du port.", 'histoire')
site('bonsecours', "Chapelle Notre-Dame-de-Bon-Secours", 45.509812, -73.551073, 'edifice',
     "Chapelle voulue par Marguerite Bourgeoys (1657), rebâtie en 1771 et toujours debout en 1925.", 'histoire')
site('raymond', "985, rue Saint-Denis", 45.5112, -73.5585, 'approx',
     "Adresse publiée dans l'annonce, sur la numérotation des rues nord-sud révisée en 1924. Position estimée, au sud du boulevard Dorchester, dans le Quartier latin.")
site('auclair', "662, rue Saint-Hubert", 45.5127, -73.5539, 'approx',
     "Adresse publiée dans la page « Nos œuvres », avec le téléphone Est 5558. Position estimée près de la rue Viger.")
site('hedwige', "769 est, rue Saint-Paul", 45.5115, -73.5508, 'approx',
     "Adresse publiée dans la page « Nos œuvres », avec le téléphone Main 1860. Il s'agit de l'ancienne numérotation est-ouest. "
     "La position est estimée à l'extrémité est de la rue Saint-Paul, dans le faubourg Québec.")
site('helene', "719 ouest, rue Saint-Paul", 45.5001, -73.5573, 'approx',
     "Adresse publiée dans l'annonce, sur l'ancienne numérotation est-ouest. "
     "La position est estimée près de la rue McGill, à l'ouest du Vieux-Montréal.")
site('bousquet', "12 est, boulevard Saint-Joseph", 45.52245, -73.59095, 'approx',
     "Adresse publiée par l'Association des femmes d'affaires pour les inscriptions. Un petit numéro est situe la maison juste à l'est du boulevard Saint-Laurent.")
site('lessard', "1653, rue Hutchison (emplacement le long de la rue inconnu)", 45.5130, -73.5830, 'rue',
     "Adresse publiée par l'Association des femmes d'affaires. La numérotation de 1925 ne correspond pas à l'actuelle : seule la rue est sûre.")
# Québec / Canada / Amériques
site('troisrivieres', "Trois-Rivières", 46.343233, -72.542849, 'ville',
     "Ville de la Mauricie, siège du cercle d'études Marie-de-l'Incarnation, affilié aux Cercles d'études des Canadiennes françaises.", 'quebec')
site('sherbrooke', "Sherbrooke", 45.403271, -71.889038, 'ville',
     "Ville des Cantons de l'Est, où la Fédération Saint-Jean-Baptiste locale a une section féminine.", 'quebec')
site('quebec', "Québec — Hôtel du Parlement", 46.808683, -71.214199, 'ville',
     "Capitale provinciale. Les Cercles de Fermières, fondés en 1915, relèvent du ministère de l'Agriculture.", 'quebec')
site('ursulines', "Monastère des Ursulines de Québec", 46.812065, -71.209098, 'edifice',
     "Monastère fondé en 1639, toujours en activité en 1925.", 'histoire')
site('vercheres', "Verchères", 45.772785, -73.355442, 'village',
     "Seigneurie de la famille Jarret de Verchères, où Madeleine défend le fort en 1692.", 'histoire')
site('ottawa', "Ottawa", 45.422839, -75.703063, 'ville',
     "Capitale fédérale. En octobre 1925 s'y tient le congrès du Canadian Council on Child Welfare, qui comporte une séance française.", 'canada')
site('london', "London (Ontario)", 42.983675, -81.249607, 'ville',
     "Ville du sud-ouest de l'Ontario, adresse donnée pour Kathleen Derry.", 'canada')
site('grandpre', "Grand-Pré — Acadie", 45.106806, -64.313453, 'region',
     "Cœur symbolique de l'Acadie, lieu de la Déportation de 1755 et but du « voyage en Acadie » des Canadiens français. Le site devient parc commémoratif en 1922.", 'canada')
site('lowell', "Lowell (Massachusetts)", 42.641444, -71.308533, 'ville',
     "Ville textile de Nouvelle-Angleterre, foyer d'une importante émigration canadienne-française (« Petit Canada »). "
     "Ses associations féminines sont affiliées à la FNSJB.", 'monde')
# Europe / monde
site('geneve', "Genève — Société des Nations et Bureau international du Travail", 46.21489, 6.151058, 'ville',
     "Siège de la Société des Nations (Secrétariat au Palais Wilson) et du BIT en 1925. L'Assemblée siège chaque septembre à la salle de la Réformation. "
     "R. Dandurand, président de l'Assemblée de 1925, y décrit dans sa conférence le rôle des déléguées.", 'monde')
site('oslo', "Oslo (Kristiania jusqu'au 1er janvier 1925) — Université", 59.914944, 10.736348, 'edifice',
     "La capitale norvégienne reprend le nom d'Oslo le 1er janvier 1925. La revue écrit encore « Christiania ».", 'monde')
site('rome', "Rome — congrès de l'Union internationale des ligues catholiques féminines (Année sainte 1925)", 41.8933, 12.4829, 'ville',
     "Le congrès de l'Union internationale des ligues catholiques féminines se tient à Rome pendant l'Année sainte 1925. "
     "La Chronique internationale de décembre en fait le compte rendu.", 'monde')
site('patrizi', "Palazzo Patrizi, Rome", 41.8994, 12.4748, 'edifice',
     "Palais de la famille Patrizi, près de Saint-Louis-des-Français, où la marquise reçoit les congressistes.", 'monde')
site('stpierre_rome', "Basilique Saint-Pierre, Rome", 41.902157, 12.453711, 'edifice',
     "Lieu des béatifications et canonisations de l'Année sainte 1925. Bernadette Soubirous y est béatifiée le 14 juin 1925.", 'monde')
site('paris', "Paris", 48.85889, 2.32004, 'ville', "Capitale de la France, sous la IIIe République.", 'monde')
site('hulst', "Collège d'Hulst, 21, rue de Varenne, Paris", 48.853681, 2.324933, 'adresse',
     "École catholique de jeunes filles du faubourg Saint-Germain.", 'monde')
site('cherchemidi', "Rue du Cherche-Midi, Paris", 48.849804, 2.32685, 'rue',
     "Rue de la rive gauche où se trouvait l'école professionnelle évoquée dans « Patronages ».", 'monde')
site('neuilly', "Neuilly-sur-Seine", 48.884683, 2.269566, 'ville',
     "Commune de l'ouest parisien, siège d'un établissement libre d'enseignement supérieur pour jeunes filles.", 'monde')
site('troyes', "Troyes — couvent de la Congrégation de Notre-Dame", 48.297163, 4.074626, 'ville',
     "Ville natale de Marguerite Bourgeoys, où la Congrégation de Notre-Dame de Troyes forme la sœur de Maisonneuve.", 'histoire')
site('chatillon', "Châtillon-les-Dombes (auj. Châtillon-sur-Chalaronne)", 46.119457, 4.956678, 'village',
     "Paroisse où saint Vincent de Paul fonde la première Confrérie des Dames de la Charité en 1617.", 'histoire')
site('orleans', "Orléans", 47.903094, 1.908512, 'ville', "Ville où se trouvent les œuvres de première communion et de préservation évoquées dans « Patronages ».", 'histoire')
site('lourdes', "Lourdes — grotte de Massabielle", 43.097536, -0.058522, 'edifice',
     "Lieu des apparitions de 1858 et grand pèlerinage. La FNSJB organise en 1925 un pèlerinage à Lourdes et à Rome.", 'monde')
site('carthage', "Carthage (Afrique romaine) — Protectorat français de Tunisie en 1925", 36.854808, 10.330992, 'ville',
     "Lieu du martyre de Perpétue et Félicité (203). En 1925, ce sont des ruines dans le protectorat français de Tunisie.", 'histoire')
site('petang', "Pé-Tang (cathédrale du Nord, Xishiku), Pékin", 39.923929, 116.372527, 'edifice',
     "Cathédrale assiégée pendant la révolte des Boxers (1900). En 1925, Pékin est la capitale de la République de Chine (gouvernement de Beiyang).", 'histoire')
site('turin', "Turin", 45.067755, 7.682489, 'ville', "Capitale du Piémont, où la marquise de Barolo mène ses œuvres. En 1925, le royaume d'Italie est sous le gouvernement de Mussolini.", 'histoire')
site('grenoble', "Grenoble (Isère)", 45.18756, 5.735782, 'ville', "Centre des syndicats libres féminins de l'Isère.", 'monde')
site('perigueux', "Périgord (Périgueux)", 45.184021, 0.716039, 'region', "Le « vieux Périgord » que décrit son roman.", 'monde')
site('domremy', "Domrémy (Lorraine)", 48.443063, 5.675824, 'village', "Village natal de Jeanne d'Arc, canonisée en 1920.", 'histoire')
site('macon', "Mâcon (Bourgogne)", 46.303668, 4.832227, 'ville', "Ville où vécut et mourut la mère de Lamartine.", 'histoire')

# --------------------------------------------------------- women -> sites
BOARD = re.compile(r"F\.N\. ?St-J\.-B\.|Fédération Nationale", re.I)
# (id, site, sens) — custom meaning for her; '{role}' is filled in otherwise
P = []
def pin(pid, sk, sens=None): P.append((pid, sk, sens))

pin('marie lacoste gerin lajoie', 'fnsjb', "Présidente de la Fédération, elle signe la plupart de ses mentions de 1925 au nom de la FNSJB. La maison de la rue Sherbrooke, acquise sous sa présidence, matérialise l'œuvre qu'elle a cofondée en 1907.")
pin('marie lacoste gerin lajoie', 'hochelaga', "En mars, le rapport de la section d'Hochelaga mentionne son intervention auprès des ouvrières, dans un quartier où la Fédération mène ses cours populaires.")
pin('caroline dessaulles beique', 'fnsjb', "Présidente d'honneur de la FNSJB, son nom figure en tête de la page de présentation de chaque numéro : la maison de la Fédération est l'institution qu'elle parraine.")
pin('gouin', 'fnsjb', "Présidente d'honneur de la FNSJB, elle prête à la Fédération le prestige de l'épouse de l'ancien premier ministre Lomer Gouin.")
pin('antonia nantel david', 'fnsjb', "Vice-présidente d'honneur de la FNSJB, épouse du secrétaire de la Province Athanase David.")
pin('therese casgrain', 'fnsjb', "Vice-présidente d'honneur de la FNSJB en 1925, quelques années avant de mener la lutte pour le suffrage féminin.")
pin('alfred thibaudeau', 'fnsjb', "Vice-présidente de la FNSJB, elle paie les réparations de la nouvelle maison et y fait construire la grande salle de séance (mars et juin). Nommée déléguée au congrès de Rome, elle doit renoncer au voyage.")
pin('barthez', 'fnsjb', "En juin, de passage à Montréal, elle donne une causerie à la Fédération sur ses œuvres pour les soldats français et leurs familles.")
pin('irene lesage', 'croix', "Sa causerie « Autour de la Croix du Mont-Royal » (juin) prend pour sujet la croix lumineuse inaugurée six mois plus tôt.")
pin('irene lesage', 'fnsjb', "En novembre, elle offre les gâteaux de la bénédiction de la maison de la Fédération.")
for d in ['rene lemieux', 'robert taschereau', 'z p sainte marie']:
    pin(d, 'fnsjb', "Donatrice citée en novembre pour la bénédiction de la nouvelle maison de la Fédération.")
pin('wilfrid chagnon', 'fnsjb', "Donatrice citée en novembre pour la bénédiction de la maison de la Fédération.")
pin('wilfrid chagnon', 'hochelaga', "Secrétaire de la section d'Hochelaga (mars), elle consigne la vie d'une section ouvrière de l'est.")
pin('mercier', 'sourdes', "Déléguée de l'Institut des Sourdes-Muettes à la FNSJB (octobre), elle représente l'une des « œuvres » dont les dames patronnesses sont fédérées.")
pin('justine lacoste beaubien', 'stejustine', "Fondatrice (1907) et présidente de l'hôpital Sainte-Justine, dont l'œuvre est soutenue par les dons recensés dans la revue.")
pin('justine lacoste beaubien', 'ottawa', "Participe en octobre au congrès du Canadian Council on Child Welfare à Ottawa.")
pin('dartois', 'stejustine', "Déléguée de l'hôpital Sainte-Justine.")
pin('dartois', 'ottawa', "Représente l'hôpital Sainte-Justine au congrès du Child Welfare à Ottawa (novembre).")
pin('henry hamilton', 'ottawa', "Présidente de l'Assistance maternelle de Montréal, elle représente la province de Québec au congrès du Child Welfare à Ottawa.")
pin('p e marchand', 'ottawa', "Préside la séance française du congrès du Canadian Child Welfare à Ottawa (octobre).")
pin('marie rose turcot', 'ottawa', "Écrivaine et journaliste établie à Ottawa, l'adresse donnée avec son récit « L'Étoile du Berger ».")
pin('kathleen derry', 'london', "Adresse donnée pour la déléguée canadienne à la première Conférence internationale du travail (Washington, 1919), citée par Dandurand.")
for g in ['elisabeth bonnevie', 'helene vacaresco', 'henni forchhammer', 'anna bugge wicksell', 'helena swanwick', 's m allan']:
    pin(g, 'geneve', "Citée par R. Dandurand (janvier) parmi les femmes déléguées à l'Assemblée de la Société des Nations, souvent nommées rapporteuses en séance plénière.")
pin('elisabeth bonnevie', 'oslo', "Professeure à l'Université de Christiania, première femme professeure de Norvège. La ville prend le nom d'Oslo le 1er janvier 1925.")
for g in ['caroline carmichael', 'charles h thorburn']:
    pin(g, 'geneve', "Citée par Dandurand comme déléguée du Canada à la Conférence internationale du travail, qui siège à Genève.")
for g in ['florentine steenberghe engeringh', 'helene weber', 'miss fletcher', 'princesse f starhemberg', 'princesse m c giustiniani bandini', 'vicomtesse de velard']:
    pin(g, 'rome', None)
pin('rivet', 'rome', "Remplace Mme Thibaudeau et représente la FNSJB au congrès de Rome. Ses lettres, publiées en décembre, sont le regard canadien sur le congrès.")
pin('marquise patrizi', 'patrizi', "Selon la lettre de Mme Rivet, elle reçoit les congressistes dans son palais romain.")
pin('chenu', 'paris', "Présidente de l'Action sociale de la femme (Paris), citée dans la Chronique internationale sur le travail intellectuel féminin.")
pin('bernadette soubirous', 'lourdes', "Voyante de la grotte de Massabielle (1858), évoquée dans le sermon de l'abbé Blanchard.")
pin('bernadette soubirous', 'stpierre_rome', "Béatifiée à Saint-Pierre de Rome le 14 juin 1925, pendant l'Année sainte que suivent les pèlerines de la FNSJB.")
for g in ['perpetue', 'felicite']:
    pin(g, 'carthage', "Martyres de Carthage (203), évoquées en mai dans « À ceux qui vont à Rome », à propos des basiliques chrétiennes de Carthage.")
pin('jeanne mance', 'hoteldieu', "Fondatrice de l'Hôtel-Dieu (1642), célébrée en février comme cofondatrice de Montréal. L'hôpital qu'elle fonda rue Saint-Paul occupe en 1925 son bâtiment de l'avenue des Pins.")
pin('marguerite bourgeoys', 'bonsecours', "Fondatrice de la Congrégation de Notre-Dame et « première institutrice de Montréal ». La chapelle de Bon-Secours est le lieu de Ville-Marie le plus lié à son nom.")
pin('jeanne le ber', 'villemarie', "Recluse de Ville-Marie, évoquée en septembre.")
pin('jeanne loysel', 'villemarie', "Élève de Marguerite Bourgeoys à Ville-Marie, dans le récit de juin.")
pin('madeleine de la peltrie', 'ursulines', "Fondatrice laïque des Ursulines de Québec (1639), évoquée en mai.")
pin('madeleine de vercheres', 'vercheres', "Héroïne de la Nouvelle-France, défenseure du fort de Verchères en 1692.")
pin("jeanne d'arc", 'domremy', "Évoquée par Irène Lesage, qui la rapproche de Marguerite Bourgeoys (juin), et par la revue (juillet-août) comme bergère lorraine devenue sainte (canonisée en 1920).")
pin('louise de sainte marie', 'troyes', "Sœur de Paul de Chomedey de Maisonneuve, religieuse à la Congrégation de Troyes, évoquée par Irène Lesage dans sa causerie sur la croix du mont Royal.")
pin('de brie', 'chatillon', None); pin('de la chassaigne', 'chatillon', None)
pin('louise desiree houdree', 'orleans', None)
pin('juliette colbert de barolo', 'turin', "Philanthrope dont l'article « Patronages » rappelle les fondations pour la jeunesse en Italie.")
pin('ur helene de jaurias', 'petang', "Fille de la Charité, « héroïne du Pé-Tang » pendant le siège de 1900, évoquée dans « Patronages ».")
pin('rosalie rendu', 'paris', "Fille de la Charité du quartier Mouffetard, citée dans « Patronages » pour avoir ouvert un patronage.")
pin('zenaide fleuriot', 'cherchemidi', "Romancière qui, selon « Patronages », se consacre à l'école professionnelle de la rue du Cherche-Midi.")
pin('angelique faure de bullion', 'paris', "Bienfaitrice parisienne qui finance, depuis Paris, la fondation de l'Hôtel-Dieu de Montréal (panégyrique de mai).")
pin('lamartine', 'macon', "La revue (février) la montre donnant un diamant à son fils lorsqu'il quitte la maison familiale pour Paris.")
pin('pimor', 'hulst', "Directrice du collège d'Hulst, dont les témoignages sur ses élèves sont repris dans « Une statistique intéressante ».")
pin('madeleine danielou', 'neuilly', "Directrice d'un établissement d'enseignement supérieur féminin à Neuilly, citée dans « Une statistique intéressante ».")
pin('poncet', 'grenoble', "Auteure d'« Aux jeunes filles qui travaillent » (1925), fondatrice des syndicats libres féminins de l'Isère.")
pin("marquise de pindray d'ambelle", 'perigueux', "Romancière du « vieux Périgord », recensée dans le Carnet bibliographique d'octobre.")
pin('marguerite taillefer', 'grandpre', "Auteure de « Mon voyage en Acadie » (mars).")
# Lowell
for g in ['emma chapdelaine', 'chlorilda heroux', 'ant jalbert', 'hilda benoit']:
    pin(g, 'lowell', None)
pin('flore doucette', 'lowell', "Fondatrice de la Société des Franco-Américaines de Lowell, affiliée à la FNSJB, et secrétaire du comité civique (mai et octobre).")
# Trois-Rivières / Sherbrooke / Québec
for g in ['genest', 'gilbert', 'godbout', 'moreau', 'marcotte']:
    pin(g, 'troisrivieres', None)
pin('augustine marcotte', 'troisrivieres', "Secrétaire du cercle d'études Marie-de-l'Incarnation, elle signe son rapport, daté de Trois-Rivières le 20 mai 1924.")
pin('annette d coderre', 'sherbrooke', "« L'âme agissante » de la Fédération Saint-Jean-Baptiste de Sherbrooke (novembre).")
pin('millette', 'sherbrooke', "Officière de la section féminine de Sherbrooke. Sous son nom de jeune fille, Mlle Marin, elle a longtemps dirigé à Montréal l'Association des Employées de magasin.")
pin('louise dessort', 'quebec', None); pin('ouellette', 'quebec', None)
# Montréal: quartiers, paroisses, adresses
for g in ['alice belanger', 'c brousseau', 'edmond benoit', 'j o denis', 'juliette bourgeault', 'marie anna maynard', 'mathilda hamel', 'rose houde', 'yvonne belanger', 'derepentigny', 'dulude', 'painchaud']:
    pin(g, 'hochelaga', None)
pin('l demuy', 'hochelaga', "Présidente de la section d'Hochelaga : selon le rapport de mars, une assemblée se tient chez elle.")
pin('l demuy', 'maisonneuve', "Sous-cheffe d'équipe de la quête de 1925 pour la paroisse du Très-Saint-Nom-de-Jésus.")
pin('jeannette maynard', 'hochelaga', "Présidente de la section des Employées de manufactures d'Hochelaga : la première assemblée se tient chez elle.")
pin('h lefebvre', 'fnsjb', None)
pin('h lefebvre', 'hochelaga', "Présidente générale de l'Association des Employées de manufactures, elle anime les sections ouvrières de l'est.")
pin('h lefebvre', 'pstcharles', "Organise en novembre la nouvelle section de Pointe-Saint-Charles.")
pin('helene lefebvre', 'helene', "Professeure de musique (violon, violoncelle, piano, orgue, chant) et directrice de la chorale Jeanne-Mance. Son annonce paraît dans chaque numéro : c'est l'adresse de son enseignement.")
pin('hedwige lefebvre', 'hedwige', "Présidente de l'Association professionnelle des Ouvrières : son adresse personnelle sert d'adresse de contact de l'association (décembre).")
pin('auclair', 'auclair', "Présidente de l'Association des Employées de bureau : l'adresse publiée en décembre est celle où joindre l'association.")
pin('auclair', 'fnsjb', None)
pin('alice raymond', 'raymond', "Professeure de chant (« éducation et rééducation des voix », méthode Clericy du Collet) : son annonce fait de cette adresse son studio.")
pin('m louise bousquet', 'bousquet', "Présidente de l'Association des femmes d'affaires : elle reçoit chez elle les inscriptions pour la croisière et le Denier national (mai).")
pin('c ed lessard', 'lessard', "Trésorière de l'Association des femmes d'affaires, qui donne son adresse pour les renseignements sur la croisière (mai).")
pin('m l limoges', 'aird', "Abonnée dont l'étiquette d'adresse est restée sur l'exemplaire numérisé par BAnQ : une lectrice de Maisonneuve.")
pin('a wells', 'stjbls', None)
pin('despatie', 'maisonneuve', None); pin('despatie', 'stjbls', None)
pin('richer', 'maisonneuve', None)
pin('b painchaud', 'ststanislas', None); pin('b painchaud', 'stehelene', None)
pin('e painchaud', 'hochelaga', None); pin('e painchaud', 'sthenri', None); pin('e painchaud', 'stlambert', None)
pin('sicotte', 'stpierre', None)
pin('dumontier', 'cotestpaul', None)
pin('thorn', 'stehelene', None)
pin('j l larocque', 'stehelene', None)
pin('j a molleur', 'ststanislas', None)
pin('n sabourin', 'maisonneuve', "Membre du bureau de direction de la FNSJB, elle mène aussi l'équipe de quête de la paroisse du Très-Saint-Nom-de-Jésus (juillet-août).")
pin('n sabourin', 'fnsjb', None)
pin('s renaud', 'stpierre', "Trésorière de la FNSJB, elle dirige aussi l'équipe de quête de la paroisse Saint-Pierre (juillet-août).")
pin('s renaud', 'fnsjb', None)
pin('a camerlain', 'stlambert', "Cheffe d'équipe de la quête de 1925 à Saint-Lambert (juillet-août) et donatrice de la Fédération.")
pin('yolande lafleur', 'ststanislas', "Présidente du Patronage Saint-Stanislas (juin), œuvre de jeunesse de la paroisse.")

# Women known only at the level of a city or town ("ville seulement" filter, off by default in the map)
VILLES = {  # ville -> (lat, lon) of the historic centre
    'Montréal': (45.50464, -73.55697), 'Paris': (48.85661, 2.35222), 'Québec': (46.81228, -71.20544), 'Rome': (41.89332, 12.48293),
    'Poitiers': (46.5802, 0.3404), 'Saint-Sauveur-le-Vicomte': (49.3864, -1.5306), 'Saint-Rémy-de-Provence': (43.7887, 4.8316),
    'Rouen': (49.4431, 1.0993), 'Andillac': (43.9989, 1.9897), 'Cannes': (43.5528, 7.0174), 'Aix-en-Provence': (43.5297, 5.4474),
    'Les Escoumins': (48.3500, -69.3833), "L'Assomption": (45.8333, -73.4167), 'Grignan': (44.4197, 4.9086), 'Gaillac': (43.9016, 1.8970),
    'Clermont-Ferrand': (45.7772, 3.0870), 'Abbeville': (50.1054, 1.8350),
}
def city_site(ville):
    key = 'ville_' + re.sub(r'[^a-z]+', '_', __import__('unicodedata').normalize('NFKD', ville.lower()).encode('ascii', 'ignore').decode())
    if key not in S:
        lat, lon = VILLES[ville]
        site(key, f"{ville} (ville seulement)", lat, lon, 'ville',
             f"La revue ne donne pour ces femmes que la ville ({ville}) : l'épingle marque le centre historique, pas une adresse.",
             'montreal' if ville == 'Montréal' else 'monde')
    return key
# women with no place in the spreadsheet whose city can be inferred from the journal itself
INFER_VILLE = {
    'jules hone': ('Montréal', "elle donne à la souscription de la FNSJB recueillie par les équipes de quêteuses des paroisses de Montréal (juillet-août)."),
    'b lemoyne': ('Montréal', "elle signe l'illustration de couverture de chaque numéro de cette revue montréalaise et illustre son feuilleton."),
    'juliette lavergne': ('Montréal', "collaboratrice régulière de la revue montréalaise (causerie « Lamartine », « Carnet bibliographique », conte de Noël)."),
    'adine maurault': ('Montréal', "elle signe deux articles d'action sociale de la revue montréalaise (« Le logement », « Patronages »)."),
}
# precise establishments already in the gazetteer
LIEU_SITE = {'Monastère des Ursulines de Québec': 'ursulines', "Crèche d'Youville (Sœurs Grises)": 'youville'}

EXCLUDE_STATUT = {'fictif', 'type illustratif', 'légendaire/religieux'}
HISTORIQUE = {'marguerite bourgeoys', 'jeanne mance', 'jeanne le ber', 'jeanne loysel', 'madeleine de la peltrie', 'madeleine de vercheres',
              "jeanne d'arc", 'louise de sainte marie', 'de brie', 'de la chassaigne', 'louise desiree houdree', 'juliette colbert de barolo',
              'ur helene de jaurias', 'rosalie rendu', 'zenaide fleuriot', 'angelique faure de bullion', 'lamartine', 'perpetue', 'felicite',
              'bernadette soubirous'}

# ------------------------------------------------------------------ load
f = pd.read_excel(XLSX, sheet_name='femmes')
o = pd.read_excel(XLSX, sheet_name='occurrences_femmes')
f = f.where(pd.notna(f), None)
o = o.where(pd.notna(o), None)
F = {r['id']: r for _, r in f.iterrows()}
por = json.load(open(PORTRAITS))
por.pop('madeleine danielou', None)   # tomb photo, not a portrait

def occ(pid):
    rows = o[o.id == pid]
    out = []
    for _, r in rows.iterrows():
        out.append(dict(num=r['numero'], mois=r['mois'], page=int(r['page']) if r['page'] is not None else None,
                        texte=r['texte'], role=r['role'], ctx=r['contexte']))
    return out

def default_sens(pid, sk):
    rows = o[o.id == pid]
    roles = [x for x in dict.fromkeys(rows.role.dropna()) if x]
    role = roles[0] if roles else 'membre'
    role_l = role[0].lower() + role[1:]
    s = S[sk]
    if sk == 'fnsjb':
        return f"Elle figure au {('bureau de direction' if 'bureau' in role.lower() else 'cercle dirigeant')} de la Fédération ({role_l}). La maison de la rue Sherbrooke, où se réunit le bureau à partir de mai 1925, est le lieu de son engagement."
    if s['prec'] in ('paroisse', 'quartier', 'rue', 'ville') and S[sk]['groupe'] == 'montreal':
        loc = [r for r in roles if re.search(r'quête|cours|maîtresse|professeure|section|patronage', r, re.I)]
        if loc: role = loc[0]; role_l = role[0].lower() + role[1:]
        if 'cours' in role_l or 'maîtresse' in role_l or 'professeure' in role_l:
            return f"{role} : elle enseigne ici dans les cours post-scolaires de la Fédération, pour des ouvrières et des employées après leur journée de travail."
        if 'quête' in role_l or 'donatrice' in role_l:
            return f"{role} : la paroisse est l'unité de base de la campagne de souscription de la FNSJB (juillet-août), menée équipe par équipe."
        return f"{role} : la section locale est l'échelon où la Fédération rejoint les femmes de ce quartier."
    if sk == 'lowell':
        return f"{role} du comité civique de l'Association éducatrice des Franco-Américaines de Lowell (octobre)."
    if sk == 'troisrivieres':
        rr = [x['ctx'] for x in occ(pid) if x['ctx']]
        return f"Membre du cercle d'études Marie-de-l'Incarnation : {rr[0][0].lower() + rr[0][1:] if rr else ''}."
    if sk == 'quebec':
        return f"{role} : les Cercles de Fermières, fédérés à la FNSJB, relèvent du ministère de l'Agriculture à Québec."
    if sk == 'rome':
        rr = [x['ctx'] for x in occ(pid) if x['ctx']]
        lead = role if 'congrès' in role else role + ' au congrès de Rome'
        return lead + '. ' + (rr[0] + '.' if rr else '')
    rr = [x['ctx'] for x in occ(pid) if x['ctx']]
    return (rr[0] + '.') if rr else role

def precision_label(p):
    return {'adresse': 'adresse exacte', 'carrefour': 'angle de rues donné par la revue', 'approx': 'position approximative',
            'edifice': 'édifice', 'rue': 'rue (point le long de la rue)', 'paroisse': 'paroisse', 'quartier': 'quartier',
            'ville': 'ville', 'village': 'village', 'region': 'région'}[p]

# ------------------------------------------------------------- portraits
os.makedirs(os.path.join(OUT, 'portraits'), exist_ok=True)
def commons(fname, pid):
    r = requests.get('https://commons.wikimedia.org/w/api.php', params=dict(action='query', titles='File:' + fname, prop='imageinfo',
                     iiprop='url|extmetadata', iiurlwidth=240, format='json'), headers=UA, timeout=30).json()
    p = list(r['query']['pages'].values())[0]
    ii = p['imageinfo'][0]
    md = ii.get('extmetadata', {})
    clean = lambda v: re.sub('<[^>]+>', '', html.unescape(v.get('value', ''))).strip() if v else ''
    ext = os.path.splitext(ii['thumburl'].split('?')[0])[1].lower() or '.jpg'
    local = 'portraits/' + re.sub(r'[^a-z0-9]+', '_', pid) + ext
    img = requests.get(ii['thumburl'], headers=UA, timeout=60).content
    open(os.path.join(OUT, local), 'wb').write(img)
    return dict(src=local, page=ii['descriptionurl'], licence=clean(md.get('LicenseShortName')), auteur=clean(md.get('Artist'))[:120])

# ----------------------------------------------------------------- build
pinned_ids = {p[0] for p in P}
women, pins = {}, []
cache = {}
pc = os.path.join(OUT, 'portraits', '_cache.json')
if os.path.exists(pc): cache = json.load(open(pc))

def died_before_1925(d):
    m = re.match(r'\s*(\d{1,4})', str(d)) if d else None
    return bool(m) and int(m.group(1)) < 1925

def woman(pid):
    if pid in women: return
    r = F[pid]
    w = dict(id=pid, nom=r['nom'], imprime=r['nom_imprime'], statut=r['statut'], role_cat=r['categorie_role'], roles=r['roles'],
             naissance=r['naissance'], deces=r['deces'], bio=r['bio'], bio_source=r['bio_source'],
             liens={k: r[k] for k in ['wikidata', 'wikipedia_fr', 'wikipedia_en', 'dcb'] if r[k]},
             historique=pid in HISTORIQUE or died_before_1925(r['deces']), occ=occ(pid), portrait=None)
    pr = por.get(pid, {})
    fname = pr.get('p18') or pr.get('wp_image')
    if fname:
        if pid not in cache:
            for attempt in range(5):
                try:
                    cache[pid] = commons(fname, pid); time.sleep(2); break
                except Exception as e:
                    print('portrait retry', pid, attempt, e); time.sleep(15 * (attempt + 1))
        w['portrait'] = cache.get(pid)
    women[pid] = w

for pid, sk, sens in P:
    if pid not in F: print('MISSING', pid); continue
    woman(pid)
    pins.append(dict(w=pid, s=sk, sens=sens or default_sens(pid, sk)))

# Montreal board members without other pin -> fnsjb ; others -> list
ok = f[~f.statut.isin(EXCLUDE_STATUT)]
unplaced = []
for _, r in ok.iterrows():
    pid = r['id']
    if pid in pinned_ids or str(r['nom']).startswith('['): continue
    rows = o[o.id == pid]
    roles = ' '.join(rows.role.dropna().astype(str))
    if BOARD.search(roles) and re.search(r"bureau|présidente|secrétaire|trésorière|vice", roles, re.I):
        woman(pid); pins.append(dict(w=pid, s='fnsjb', sens=default_sens(pid, 'fnsjb'))); pinned_ids.add(pid)
    elif r['lieu_principal'] in LIEU_SITE:
        woman(pid); pins.append(dict(w=pid, s=LIEU_SITE[r['lieu_principal']], sens=default_sens(pid, LIEU_SITE[r['lieu_principal']]))); pinned_ids.add(pid)
    elif pid in INFER_VILLE:
        # no place in the spreadsheet; city inferred from the journal context (stated in the popup)
        ville, why = INFER_VILLE[pid]
        woman(pid); pins.append(dict(w=pid, s=city_site(ville), sens=f"Aucun lieu n'est donné pour elle ; {ville} est déduit : {why}", vague=True)); pinned_ids.add(pid)
    elif r['ville'] and r['ville'] in VILLES:
        # only a city/town is known: pinned at the city, hidden unless the "ville seulement" filter is on
        sk = city_site(r['ville'])
        rr = [x['ctx'] for x in occ(pid) if x['ctx']]
        sens = f"La revue ne la rattache qu'à une ville : {r['ville']}." + (f" Contexte : {rr[0]}." if rr else '')
        if r['lieu_principal'] and r['lieu_principal'] != r['ville']:
            sens += f" Lieu évoqué : {r['lieu_principal']} (non localisé plus précisément)."
        woman(pid); pins.append(dict(w=pid, s=sk, sens=sens, vague=True)); pinned_ids.add(pid)
    else:
        woman(pid); unplaced.append(pid)
json.dump(cache, open(pc, 'w'), ensure_ascii=False, indent=1)

for w in women.values():
    w['precisions'] = None
data = dict(sites={k: dict(v, prec_label=precision_label(v['prec'])) for k, v in S.items()},
            women=women, pins=pins, unplaced=unplaced,
            built=time.strftime('%Y-%m-%d'))
with open(os.path.join(OUT, 'data.js'), 'w') as fh:
    fh.write('window.DATA = ' + json.dumps(data, ensure_ascii=False, default=str) + ';\n')
print('women', len(women), 'pins', len(pins), 'pinned women', len({p['w'] for p in pins}), 'unplaced', len(unplaced),
      'portraits', sum(1 for w in women.values() if w['portrait']))
