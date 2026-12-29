---
title: Suivi du secteur productif infra-annuel ICAE et PIB Nowcast
emoji: 📊
colorFrom: blue
colorTo: indigo
sdk: docker
app_port: 7860
pinned: false
license: other
---

# Suivi du secteur productif infra-annuel — ICAE et PIB Nowcast

Application de la **Banque des États de l'Afrique Centrale (BEAC)**, DERSRI. Elle calcule l'**Indice
Composite des Activités Économiques (ICAE)** des pays de la CEMAC, prolonge les séries, estime le PIB
trimestriel récent (nowcast) et prépare les notes Word.

Application en ligne : https://huggingface.co/spaces/Born237/ICAE_NOWCAST

## Installer et lancer (Windows, Python 3.12)

```powershell
git clone -b streamlit-app https://github.com/alannmatis2503/ICAE_NOWCAST.git
cd ICAE_NOWCAST
```

```powershell
pip install -r requirements.txt
streamlit run app.py
```

Ensuite, un double-clic sur `Lancer_ICAE.bat` suffit. L'application s'ouvre à l'adresse
http://localhost:8501.

À la première ouverture, créez le compte administrateur, puis les autres comptes dans **Gestion des
accès**.

L'application ne répond qu'à ce poste. Pour la partager depuis un serveur :
`streamlit run app.py --server.address=0.0.0.0`. Les comptes ne protègent les données que dans ce cas,
ou en ligne : sur son propre poste, chacun peut créer le compte administrateur.

ARIMA est facultatif : `pip install pmdarima`.

## Réglages (variables d'environnement)

| Variable | Rôle | Valeur par défaut |
|---|---|---|
| `ICAE_DOSSIER_CLASSEURS` | Dossier des classeurs pays et CEMAC | `01_Classeurs_ICAE`, cherché dans les dossiers parents |
| `ICAE_FICHIER_COMPTES` | Fichier des comptes | `donnees_acces/comptes.json` |

Le fichier des comptes contient des empreintes de mots de passe, jamais les mots de passe. Ne le publiez
pas (il est exclu par `.gitignore`).

## Mise en ligne (Hugging Face)

Le `Dockerfile` sert à Hugging Face. Dans *Settings → Variables and secrets* du Space, ajoutez en
**secret** :

| Secret | Rôle |
|---|---|
| `ICAE_ADMIN_MOT_DE_PASSE` | Obligatoire. Mot de passe du compte `admin`, au moins 8 caractères |
| `ICAE_COMPTES` | Inutile avec le disque ci-dessous. Autres comptes : texte à copier depuis la page *Gestion des accès* |

Sans le premier, personne ne peut se connecter.

Pour conserver les comptes, un *Storage Bucket* **privé** est branché au Space sur `/data` (*Settings →
Storage Buckets*, en lecture et écriture). L'application y écrit `comptes.json`. Sans lui, les comptes sont
effacés à chaque redémarrage.

Les fichiers importés passent par les serveurs de Hugging Face : n'y chargez pas de données
non publiées sans l'accord de la BEAC.

## Organisation

```
app.py        Connexion et navigation
config.py     Chemins, pays, secteurs, poids, couleurs
core/         Calculs : ICAE, trimestres, CEMAC, prévisions, désagrégation, nowcast, rédaction, accès
io_utils/     Lecture des classeurs, exports Excel en formules, notes Word
ui/           État partagé entre modules, graphiques, connexion
ecrans/       Une page par module
tests/        Tests automatiques
Dockerfile    Mise en ligne sur Hugging Face
```

## Tester

```powershell
pip install pytest
python -m pytest tests
```

Les tests comparent l'ICAE des pays et de la CEMAC aux classeurs de référence. À relancer après chaque
modification du code.

Usage interne BEAC. Tous droits réservés.
