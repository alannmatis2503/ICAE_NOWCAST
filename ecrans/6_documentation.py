"""Page Documentation / Aide."""
import streamlit as st

from config import CLOUD_MODE, CONSOLIDES, PIB_REF_YEAR, etiquette_pays, COUNTRY_CODES
from core.forecast_engine import NOMS_METHODES, arima_disponible
from core.redaction import _ACCROCHE

DOSSIER = ("- **En ligne**, les fichiers importés sont traités sur les serveurs de Hugging Face. Pour des "
           "données non publiées, utilisez l'application installée sur le poste." if CLOUD_MODE else
           f"- **Dossier des classeurs ICAE** : l'application lit directement `{CONSOLIDES}`. Pour un "
           "autre dossier, définir la variable Windows `ICAE_DOSSIER_CLASSEURS`.")

st.title("📄 Documentation")
t = st.tabs(["Démarrer", "Calcul de l'ICAE", "Contributions", "Prévisions", "Nowcast", "CEMAC",
             "Rapports", "Fichiers Excel", "Accès"])

with t[0]:
    st.markdown(f"""
### Parcours habituel
1. **Module 1** : charger le classeur d'un pays, vérifier l'année de base et les pondérations, lancer
   le calcul.
2. **Module 2** : prolonger les séries, choisir ou corriger les prévisions, puis *Valider et
   recalculer l'ICAE*.
3. **Module 3** : charger le PIB et estimer les trimestres qui ne sont pas encore publiés.
4. **Module 4** : agréger les six pays (accès CEMAC).
5. **Module 5** : relire, compléter et télécharger la note Word.

Les résultats passent d'un module à l'autre tant que la page du navigateur reste ouverte. Ils ne sont
pas enregistrés : téléchargez les classeurs à conserver. Quand un fichier ou un paramètre change après
un calcul, un avertissement ⚠️ demande de relancer le calcul.

### D'où viennent les fichiers
- **Importer un fichier** : le fichier est choisi sur le poste.
{DOSSIER}

### Codes des pays
""" + "\n".join(f"- {etiquette_pays(c)}" for c in COUNTRY_CODES))

with t[1]:
    st.markdown(r"""
### Étapes
**1. Taux de croissance symétrique** de chaque variable :
$$C_{j,t} = 200 \times \frac{X_{j,t} - X_{j,t-1}}{X_{j,t} + X_{j,t-1}}$$
Il n'est calculé que si les deux mois sont renseignés.

**2. Pondération** : inverse de l'écart-type $\sigma_j$ des taux, multiplié par le PRIOR $b_j$ :
$$a_j = \frac{1/\sigma_j}{\sum_k 1/\sigma_k}, \qquad p_j = \frac{a_j\, b_j}{\sum_k a_k\, b_k}$$

**3. Taux composite et indice** :
$$S_t = \sum_j p_j\, C_{j,t}, \qquad I_t = I_{t-1} \times \frac{200 + S_t}{200 - S_t}$$

**4. Base 100** : l'indice est divisé par sa moyenne sur l'année de base.

L'ICAE trimestriel est la moyenne des trois mois. Le glissement annuel (GA) compare un trimestre au même
trimestre de l'année précédente, le glissement trimestriel (GT) au trimestre précédent.

### Écart-type : trois réglages
| Réglage | Calcul |
|---|---|
| Fixe | Écart-type des taux pendant l'année de base (cas général) |
| Glissant | Écart-type des mois précédents ; les poids changent chaque mois |
| Uniforme | Même valeur pour toutes les variables ; seul le PRIOR compte |

Le réglage du classeur est reconnu à la lecture. La **Guinée équatoriale** utilise « Uniforme ». Le
**Tchad** a 2015 pour année de base, les autres pays 2023.

### Écarter une variable
Mettre son statut à « Inactif » ou son PRIOR à 0 : les deux ont le même effet.
""")

with t[2]:
    st.markdown(r"""
### Contributions sectorielles
La somme des contributions est **exactement égale au glissement annuel**, sans coefficient correcteur.

**1. En points d'indice.** La formule de l'indice équivaut à
$$ICAE_t - ICAE_{t-1} = S_t \times \frac{ICAE_t + ICAE_{t-1}}{200}$$
La variation mensuelle se répartit donc sans reste entre les variables :
$$\Delta_{j,t} = p_j\, C_{j,t} \times \frac{ICAE_t + ICAE_{t-1}}{200}$$

**2. Sur un an.** On cumule les $\Delta$ de chaque secteur, puis on prend la moyenne trimestrielle
$N_{s,T}$ de ce cumul. La contribution du secteur $s$ est
$$c_{s,T} = 100 \times \frac{N_{s,T} - N_{s,T-4}}{ICAE_{T-4}}, \qquad \sum_s c_{s,T} = GA_T$$

**Lecture.** « +3,4 points » : sans ce secteur, le glissement annuel aurait été plus faible de 3,4 points
de pourcentage.

L'ancienne version multipliait les contributions par un coefficient pour les ramener au GA. Quand leur
somme était proche de zéro ou négative, les valeurs explosaient ou changeaient de signe.

### Contributions des pays à l'ICAE CEMAC
Part du pays dans l'indice CEMAC (poids × ICAE rebasé), moins cette part un an plus tôt, rapportée à
l'ICAE CEMAC d'un an plus tôt. La somme est égale au GA de la CEMAC.
""")

with t[3]:
    st.markdown("""
### Prévision univariée
Chaque série est prolongée à partir de son seul passé. La prévision part de la **dernière observation de
la variable** : si elle s'arrête avant les autres, les mois manquants sont aussi prévus.

| Code | Méthode |
|---|---|
""" + "\n".join(f"| {c} | {n} |" for c, n in NOMS_METHODES.items()) + (
        "" if arima_disponible() else
        "\n\nARIMA n'est pas proposé sur ce poste : il demande `pip install pmdarima`.") + """

La tendance linéaire porte sur les 24 derniers mois, les 12 derniers trimestres ou les 10 dernières années.
La saison est de 12 mois ou de 4 trimestres. La méthode saisonnière n'existe pas pour des données annuelles.

### Choix de la méthode
Chacune des dernières observations est prévue avec les seules données qui la précèdent (**fenêtre de
test**), puis comparée à la valeur réelle.
- **MAPE** : erreur moyenne en pourcentage. Vide si une valeur est proche de zéro.
- **MAE** : erreur moyenne dans l'unité de la variable.
- **RMSE** : comme la MAE, mais les grosses erreurs comptent davantage.

La méthode à l'erreur la plus faible est proposée ; elle peut être changée, et chaque valeur prévue peut
être corrigée à la main.

### Désagrégation temporelle
Transforme une série annuelle en série trimestrielle ou mensuelle ; la somme redonne la valeur annuelle.

| Méthode | Principe |
|---|---|
| Chow-Lin | Suit le profil d'indicateurs, écarts autocorrélés |
| Fernandez / Ecotrim | Suit le profil d'indicateurs, écarts en marche aléatoire |
| Denton-Cholette | Sans indicateur : le profil le plus lisse possible |
| Uniforme | Valeur annuelle divisée par le nombre de périodes |

Les indicateurs sont rapprochés **par date**. Il faut au moins cinq années complètes en commun ; sinon
l'application utilise Denton-Cholette et le signale.
""")

with t[4]:
    st.markdown("""
### Principe
Les indicateurs mensuels vont plus loin que le PIB. Les modèles apprennent leur lien avec le PIB sur le
passé, puis estiment les **trimestres postérieurs au dernier PIB connu**. Si les indicateurs s'arrêtent en
même temps que le PIB, il n'y a rien à estimer : prolongez-les dans le Module 2.

### Glissement annuel ou niveau
- **Glissement annuel (GA)**, réglage par défaut : le GA du PIB est expliqué par celui des indicateurs
  (borné à ±100 %), puis appliqué au PIB du même trimestre de l'année précédente.
- **Niveau** : le PIB est expliqué directement par le niveau des indicateurs. L'estimation peut faire un
  saut par rapport au dernier PIB connu.

| Modèle | Le PIB est expliqué par |
|---|---|
| Bridge | le facteur commun des indicateurs, son retard, et les deux indicateurs les plus corrélés, retardés d'un trimestre |
| U-MIDAS | l'indicateur le plus corrélé et ses deux retards |
| PC | les premières composantes principales des indicateurs |
| DFM (simplifié) | le facteur commun et son retard |

**Trimestres de validation** : les derniers PIB connus sont retirés puis estimés. Le RMSE obtenu sert à
recommander un modèle. Il est comparé à un **repère** : le dernier GA connu, simplement prolongé. Un modèle
qui ne fait pas mieux n'apporte rien. L'erreur d'ajustement, toujours plus faible, ne mesure pas la qualité d'une
prévision.

### Fichier du PIB
Périodes en première colonne (`2014` pour l'annuel, `2014T1` pour le trimestriel), une colonne par pays. Un
PIB annuel est d'abord trimestrialisé.

### Passage du mensuel au trimestriel
| Type | Exemples | Calcul |
|---|---|---|
| Flux | production, exportations, recettes | Somme ; un trimestre incomplet est ramené à trois mois |
| Taux | prix, taux, ratios | Moyenne |
| Stock | monnaie, crédits | Dernière valeur |

### Choix des indicateurs
- **Codification** : les variables actives de l'ICAE.
- **ACP et corrélation avec le PIB** : sur données annuelles ; seules les variables qui dépassent les deux
  seuils sont reprises. À refaire tous les deux ou trois ans.
""")

with t[5]:
    st.markdown(rf"""
### Agrégation
Chaque ICAE est ramené à 100 sur une **année de base commune**, puis pondéré par le PIB :
$$ICAE^{{CEMAC}}_t = \sum_i w_i \times ICAE_{{i,t}}, \qquad w_i = \frac{{PIB_i}}{{\sum_k PIB_k}}$$

Les poids par défaut sont les PIB de {PIB_REF_YEAR}. Ils peuvent être modifiés dans le tableau, ou lus dans
un fichier de PIB annuel (années en lignes et pays en colonnes, ou l'inverse).

Si un pays n'a pas de donnée un mois donné, les poids des autres sont augmentés en proportion. La période
proposée est celle que tous les pays couvrent.

### PIB Nowcast
Somme des PIB trimestriels, observés puis estimés, des pays traités dans le Module 3. Tant que les six pays
ne sont pas traités, le total affiché est partiel et signalé comme tel.
""")

with t[6]:
    st.markdown("""
### Note ICAE
Le texte proposé décrit les chiffres des deux trimestres choisis : évolution, contributions, comparaison
avec le trimestre et l'année précédents. **Il ne donne pas les causes** : ajoutez-les dans « Complément de
l'analyste ». Vos modifications sont conservées tant que le trimestre, le pays et le calcul ne changent pas.

| Situation détectée | Exemple d'accroche |
|---|---|
""" + "\n".join(f"| {k.replace('_', ' ').capitalize()} | {v[0].format(de='du pays')}. |"
                for k, v in _ACCROCHE.items()) + """

La situation est déduite du signe du GA et de sa comparaison avec le trimestre précédent, après arrondi à
une décimale.

### Importer un fichier
Le Module 5 accepte un classeur ICAE de pays, y compris exporté par l'application, ou un tableau simple
avec les colonnes `Trimestre` et `GA_Trim`. `ICAE_Trim`, `GT_Trim` et une feuille `Contributions` (une
colonne par secteur) sont facultatifs.
""")

with t[7]:
    st.markdown("""
### Classeur d'un pays
| Feuille | Contenu |
|---|---|
| `Consignes` | Année de base |
| `Codification` | Code, Label, Secteur, PRIOR, Statut |
| `Donnees_calcul` | Dates en colonne A, une série par colonne |

Seules `Codification` et `Donnees_calcul` sont obligatoires.

### Classeurs exportés
Toutes les étapes du calcul sont en **formules Excel** : modifier une donnée, un PRIOR ou un statut dans
Excel met les résultats à jour.

| Export | En formules | En valeurs |
|---|---|---|
| ICAE d'un pays | Taux, poids, indice, ICAE, contributions, trimestres | Données d'origine et prévues |
| Prévisions | MM, NS, CS, TL, erreurs, valeur retenue | ARIMA, ETS |
| Nowcast | GA, PIB prolongé, erreurs, agrégation trimestrielle | Estimations des modèles |
| CEMAC | Rebasage, agrégat, GA, contributions | ICAE des pays, PIB |
| Désagrégation | Contrôle des sommes annuelles | Chow-Lin, Fernandez, Denton |

ARIMA, ETS, les modèles de nowcast et la désagrégation reposent sur des algorithmes qu'Excel ne peut pas
refaire ; leurs résultats sont copiés et signalés dans la feuille `Notes_export`.

Ouvrez le fichier dans Excel et cliquez sur *Activer la modification* s'il s'ouvre en mode protégé.
""")

with t[8]:
    st.markdown("""
### Comptes
Le premier compte créé est administrateur. Il crée les autres dans **Gestion des accès**.

| Accès donné | Ce qui s'ouvre |
|---|---|
| Un ou plusieurs pays | Modules 1, 2, 3 et 5, pour ces pays seulement |
| CEMAC | Module 4, avec les ICAE des six pays, et note CEMAC |
| Administrateur | Tout, et la gestion des comptes |

Le contrôle porte sur les données chargées, pas seulement sur les menus : le fichier d'un pays non autorisé
est refusé. Après cinq mots de passe erronés, le compte est bloqué quelques minutes.

Ces droits s'appliquent **dans l'application**. Ils ne protègent pas les fichiers Excel du poste ou du
réseau : c'est le rôle des droits du dossier.
""")
