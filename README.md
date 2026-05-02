# automate-linkedin-posting

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE) [![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB.svg)](https://www.python.org/) [![CI](https://img.shields.io/github/actions/workflow/status/tanguychenier/automate-linkedin-posting/lint.yml?branch=main&label=lint)](.github/workflows/lint.yml) [![Code style: Ruff](https://img.shields.io/badge/lint-ruff-261230.svg)](https://docs.astral.sh/ruff/)

> Programmer et publier des posts LinkedIn depuis un fichier `.docx`, via l'API officielle UGC Posts. Un petit utilitaire en ligne de commande qui génère des brouillons `.docx` datés, tourne en arrière-plan, et publie automatiquement chaque brouillon arrivé à son créneau.

[Français](#français) - [English](#english)

---

## Français

Ce README est rédigé comme un **cours**. Il s'adresse à des développeurs francophones débutants à intermédiaires : on pose le contexte, on définit chaque terme technique, puis on agit. Aucun exercice, aucune devinette : tout ce qu'il faut savoir est écrit.

### Sommaire

1. [À quoi ça sert](#à-quoi-ça-sert)
2. [Glossaire express](#glossaire-express)
3. [Comment ça marche (vue d'ensemble)](#comment-ça-marche-vue-densemble)
4. [Prérequis](#prérequis)
5. [Installation](#installation)
6. [Configurer LinkedIn (étape par étape)](#configurer-linkedin-étape-par-étape)
7. [Configurer le projet (`.env`)](#configurer-le-projet-env)
8. [Utilisation](#utilisation)
9. [Format des fichiers générés](#format-des-fichiers-générés)
10. [Limites de l'API LinkedIn](#limites-de-lapi-linkedin)
11. [Sécurité (OWASP-friendly)](#sécurité-owasp-friendly)
12. [Architecture du code](#architecture-du-code)
13. [Tests et qualité](#tests-et-qualité)
14. [Pannes fréquentes (FAQ)](#pannes-fréquentes-faq)
15. [Pour aller plus loin](#pour-aller-plus-loin)

### À quoi ça sert

Trois fonctions, accessibles via un menu numéroté :

1. **Générer un brouillon `.docx`** dont le nom contient la date et l'heure de publication souhaitée.
2. **Lancer un superviseur** qui scrute le dossier `scheduled_posts/` toutes les heures et publie sur LinkedIn les documents dont l'horodatage tombe dans une fenêtre de plus ou moins une heure autour de l'instant courant.
3. **Tester la connexion** : un passage manuel du superviseur, utile pour valider votre `ACCESS_TOKEN` et votre `URN`.

L'idée est simple : rédiger ses posts dans Word ou LibreOffice (correcteur, historique de versions, copier-coller depuis un brouillon Notion) plutôt que dans la zone de texte web de LinkedIn, et différer leur publication.

### Glossaire express

Ces termes reviennent partout dans la documentation officielle de LinkedIn : autant les fixer dès maintenant.

- **API (Application Programming Interface)** : une interface HTTP fournie par LinkedIn (URL + JSON) que votre programme appelle pour publier à votre place.
- **UGC (User Generated Content)** : la famille d'endpoints `/v2/ugcPosts` qui sert à publier du texte ou des médias sur le mur d'un membre ou d'une page entreprise.
- **OAuth 2.0** : protocole standard d'autorisation. Au lieu d'envoyer votre mot de passe à l'application, vous délivrez un **token** signé qui dit "cette app a le droit de publier à ma place, et seulement ça".
- **Scope OAuth** : la *permission* demandée pendant l'autorisation. Pour publier sur le feed du membre, le scope nécessaire s'appelle `w_member_social`.
- **Access token** : la chaîne secrète (Bearer token) renvoyée par l'OAuth, à mettre dans l'en-tête `Authorization: Bearer <token>` de chaque appel API. Durée de vie : 60 jours pour LinkedIn.
- **Refresh token** : un second jeton, à durée de vie plus longue, qui permet de redemander un nouvel `access token` *sans* refaire passer l'utilisateur dans l'écran de consentement. LinkedIn ne fournit le refresh token que pour certains partenariats (Marketing Developer Platform). Pour un usage personnel, on régénère un access token tous les 60 jours.
- **URN (Uniform Resource Name)** : identifiant stable d'une entité LinkedIn. Pour un membre : `urn:li:person:<ID>`. Seul `<ID>` doit être collé dans le `.env`.
- **`.docx parsing`** : extraction du texte d'un fichier Word. Un `.docx` est en réalité une archive ZIP qui contient du XML (norme OpenXML). La bibliothèque `python-docx` ouvre cette archive et expose les paragraphes ; le formatage avancé (gras, listes imbriquées, images inline) n'est **pas** transmis à LinkedIn dans cette version.
- **Rate limit** : quota d'appels API. LinkedIn limite la publication UGC à environ **150 posts par membre par jour** par application. En cas de dépassement, l'API renvoie un HTTP 429.
- **Cron** : convention Unix pour exprimer une planification (`0 * * * *` = toutes les heures pile). Ce projet n'utilise pas cron mais `APScheduler`, une bibliothèque Python qui joue le même rôle dans le processus.

### Comment ça marche (vue d'ensemble)

Le schéma logique tient en trois acteurs.

```text
+--------------------+      écrit       +-----------------------+
|  Vous (Word/LO)    |  ------------>  |  scheduled_posts/     |
|  édite le .docx    |                 |   ___DD_MM_YYYY__HH_MM |
+--------------------+                 +-----------+-----------+
                                                   |
                                                   |  toutes les heures
                                                   v
                                       +-----------------------+
                                       |  APScheduler          |
                                       |  (BlockingScheduler)  |
                                       +-----------+-----------+
                                                   |
                                                   |  si l'horodatage du nom
                                                   |  tombe dans [maintenant - 1h ;
                                                   |             maintenant + 1h]
                                                   v
                                       +-----------------------+
                                       |  python-docx          |
                                       |  extrait le texte     |
                                       +-----------+-----------+
                                                   |
                                                   v
                                       +-----------------------+
                                       |  POST /v2/ugcPosts    |
                                       |  Bearer ACCESS_TOKEN  |
                                       +-----------------------+
```

1. Vous lancez `python main.py` puis choisissez `1` : le programme demande la date et l'heure cible et génère un fichier `scheduled_posts/___24_05_2026__09_30.docx` que vous éditez à votre rythme.
2. Vous relancez `python main.py` puis choisissez `2` : `APScheduler` enregistre une tâche qui s'exécute toutes les heures dans le même processus. Tant que ce terminal reste ouvert, le superviseur tourne.
3. À chaque tic d'horloge, le superviseur liste `scheduled_posts/*.docx`, parse l'horodatage codé dans chaque nom de fichier, et publie ceux qui tombent dans la fenêtre `[maintenant - 1h ; maintenant + 1h]`. Le contenu est extrait via `python-docx`, puis envoyé en JSON à `POST https://api.linkedin.com/v2/ugcPosts` avec votre `ACCESS_TOKEN` en en-tête.
4. Si LinkedIn répond `201 Created`, le post est en ligne. Sinon le code applique jusqu'à trois nouvelles tentatives en cas d'erreur réseau, 429 (rate limit), ou 5xx ; les erreurs 4xx déterministes (401, 403) sont remontées immédiatement.

Le fichier n'est **pas** supprimé après publication. Si vous relancez le superviseur dans la même fenêtre d'une heure, le post sera renvoyé : pensez à déplacer ou archiver les `.docx` déjà postés.

### Prérequis

| Élément | Version recommandée | Pourquoi |
| --- | --- | --- |
| Python | 3.8 ou plus récent | `from __future__ import annotations`, `pathlib`, type hints natifs. |
| pip | récent | Pour installer les dépendances. |
| Compte LinkedIn | personnel ou professionnel | Cible de la publication. |
| Compte développeur LinkedIn | gratuit | Pour créer une application et obtenir un `access token`. Voir ci-dessous. |
| Connexion sortante HTTPS | port 443 | Vers `api.linkedin.com`. |

### Installation

```sh
git clone https://github.com/tanguychenier/automate-linkedin-posting.git
cd automate-linkedin-posting
python -m venv .venv
source .venv/bin/activate           # Windows : .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env                 # puis renseignez ACCESS_TOKEN et URN
python main.py
```

Le `venv` (environnement virtuel) isole les dépendances de ce projet du reste du système ; c'est la bonne hygiène Python par défaut.

### Configurer LinkedIn (étape par étape)

C'est l'étape la plus souvent absente des README de ce type. Voici la marche à suivre complète.

#### 1. Créer une application LinkedIn

1. Allez sur [LinkedIn Developers](https://www.linkedin.com/developers/apps) et cliquez sur **Create app**.
2. Remplissez les champs : nom, page entreprise associée (vous pouvez créer une page bidon si vous n'en avez pas), logo carré de 100x100 pixels, conditions d'utilisation.
3. Une fois l'app créée, ouvrez l'onglet **Auth**. Notez les valeurs **Client ID** et **Client Secret** : elles serviront à signer la demande d'OAuth.

#### 2. Demander le bon produit

LinkedIn segmente ses APIs en *products*. Sur l'onglet **Products** :

- Activez **Sign In with LinkedIn using OpenID Connect** (gratuit, immédiat).
- Activez **Share on LinkedIn** : c'est ce produit qui débloque le scope `w_member_social` nécessaire pour publier via UGC.

Le scope **`w_member_social`** signifie *write — publier sur le réseau social du membre*. Sans lui, l'API renvoie 403.

#### 3. Configurer les redirect URLs

Dans l'onglet **Auth**, ajoutez au moins une **Authorized redirect URL**. Pour un usage local, `http://localhost:8000/callback` fait l'affaire. Cette URL est celle vers laquelle LinkedIn renverra le navigateur après que vous aurez cliqué sur *Allow*.

#### 4. Récupérer l'`access token`

LinkedIn impose le flow **authorization code** (pas de mot de passe direct). Trois manières classiques :

**Option A — Outil officiel (le plus simple).**
Dans l'app LinkedIn, onglet **Auth**, section *OAuth 2.0 tools*, cliquez sur **Generate token**. Cochez `w_member_social`. Copiez le token affiché : c'est votre `ACCESS_TOKEN`. Durée de vie : 60 jours.

**Option B — Postman.**
Postman fournit un client OAuth 2.0 graphique. Renseignez :
- Auth URL : `https://www.linkedin.com/oauth/v2/authorization`
- Access Token URL : `https://www.linkedin.com/oauth/v2/accessToken`
- Client ID / Client Secret : ceux de l'app
- Scope : `w_member_social`
- Callback URL : celle déclarée à l'étape 3.

Cliquez sur *Get New Access Token*, validez dans le navigateur, copiez la valeur.

**Option C — À la main avec `curl`.**
1. Ouvrez dans le navigateur :
   ```text
   https://www.linkedin.com/oauth/v2/authorization?response_type=code&client_id=<CLIENT_ID>&redirect_uri=<REDIRECT_URI>&state=<RANDOM>&scope=w_member_social
   ```
   Le paramètre `state` est une chaîne aléatoire que vous générez (ex : `python -c "import secrets; print(secrets.token_urlsafe(24))"`). LinkedIn vous le renverra à l'identique : il sert à se prémunir des attaques **CSRF** (Cross-Site Request Forgery — un site tiers qui tenterait de déclencher l'autorisation à votre insu). Vérifiez systématiquement que le `state` retourné correspond.
2. Après acceptation, votre navigateur sera redirigé vers `<REDIRECT_URI>?code=<CODE>&state=<RANDOM>`.
3. Échangez le `code` contre un token :
   ```sh
   curl -X POST https://www.linkedin.com/oauth/v2/accessToken \
     -d grant_type=authorization_code \
     -d code=<CODE> \
     -d redirect_uri=<REDIRECT_URI> \
     -d client_id=<CLIENT_ID> \
     -d client_secret=<CLIENT_SECRET>
   ```
   La réponse JSON contient `access_token` (60 jours) et, selon votre tier, `refresh_token` (1 an).

#### 5. Récupérer votre `URN`

Avec le token en main :

```sh
curl -H "Authorization: Bearer <ACCESS_TOKEN>" https://api.linkedin.com/v2/userinfo
```

La réponse contient un champ `sub` de la forme `<ID>`. Votre URN complet est `urn:li:person:<ID>` ; dans le `.env` on ne met **que** la partie `<ID>`.

(Sur les anciennes apps utilisant le scope `r_liteprofile`, l'endpoint était `https://api.linkedin.com/v2/me` et le champ s'appelait `id`.)

### Configurer le projet (`.env`)

Copiez `.env.example` en `.env` puis renseignez :

| Variable | Description | Exemple |
| --- | --- | --- |
| `ACCESS_TOKEN` | Token Bearer obtenu à l'étape 4. Scope requis : `w_member_social`. | `AQXa...` |
| `URN` | Identifiant membre (sans le préfixe `urn:li:person:`). | `abc123XYZ` |

Le fichier `.env` est listé dans `.gitignore` : il ne sera **jamais** commité. Si vous pensez avoir poussé un token par mégarde, **révoquez-le immédiatement** depuis l'onglet Auth de votre app LinkedIn.

### Utilisation

Trois choix dans le menu après `python main.py` :

- `1` — *Programmer un nouveau post sur LinkedIn* : génère un brouillon `.docx` daté.
- `2` — *Lancer en tâche de fond les posts programmés* : démarre le superviseur (`BlockingScheduler`). Laissez le terminal ouvert.
- `3` — *Lancer un test de connexion* : passe une fois sur le dossier et tente une publication si un brouillon tombe dans la fenêtre courante.

#### Faire tourner le superviseur en vrai démon

`BlockingScheduler` bloque le terminal. Pour qu'il survive à une déconnexion SSH ou un redémarrage :

- **Linux/macOS** : `systemd` (unit file `automate-linkedin-posting.service`), `tmux` ou `screen` pour un quick-fix.
- **Windows** : [NSSM](https://nssm.cc/) pour transformer le script en service Windows, ou un raccourci dans le dossier *Démarrage*.
- **Multi-plateforme** : Docker, ou `pm2` (via `pm2 start "python main.py" --name lk`).

### Format des fichiers générés

Les fichiers vivent dans `scheduled_posts/` (ce dossier est git-ignoré). Le **nom encode la date** suivant un schéma strict :

```text
___DD_MM_YYYY__HH_MM.docx
```

Exemple : `___24_05_2026__09_30.docx` sera publié dans la fenêtre 08h30-10h30 du 24 mai 2026 (sur le fuseau horaire local de la machine où tourne le superviseur).

> Important : le superviseur scrute toutes les heures. Si vous fixez 09h30 et que le tic du superviseur a lieu à 09h00 puis 10h00, votre post sera publié au plus tard à 10h00. Pour plus de précision, modifiez `interval=hours=1` dans `libs/post_on_linkedin.py` (`init`) en `interval=minutes=5` par exemple.

Les noms qui ne respectent pas ce schéma sont **ignorés silencieusement** (avec un message en jaune) — vous pouvez stocker un fichier `lecture-future.docx` dans le dossier sans qu'il soit publié.

### Limites de l'API LinkedIn

| Limite | Valeur indicative | Comportement du code |
| --- | --- | --- |
| Caractères du `shareCommentary` | 3000 | Le code refuse l'envoi et journalise un message rouge. |
| Posts par membre par jour | environ 150 (UGC) | HTTP 429 ; le code retente trois fois avec 5 secondes de back-off. |
| Durée de vie de l'access token | 60 jours | Régénérez-le manuellement (Option A ci-dessus) ou, si vous y avez droit, utilisez le refresh token. |
| Visibilité du post | `CONNECTIONS` (codé en dur) | Modifiable dans `libs/post_on_linkedin.py` (`MemberNetworkVisibility`). Valeurs : `PUBLIC` ou `CONNECTIONS`. |
| Médias (images, vidéos) | upload en 3 étapes via `assets API` | Non implémenté ici : la version actuelle n'envoie que du texte. Pour l'ajouter, il faudrait `POST /v2/assets?action=registerUpload`, puis `PUT` du binaire sur l'URL retournée, puis référencer l'asset URN dans `media` du payload UGC. |
| Markdown | non supporté | LinkedIn n'interprète pas le Markdown ; les sauts de ligne `\n` sont préservés. |

### Sécurité (OWASP-friendly)

- **Secrets jamais versionnés** : `.env` est dans `.gitignore`. `.env.example` ne contient que des placeholders.
- **Pas de log du token** : le code ne journalise jamais l'en-tête `Authorization`. Les corps de réponse sont tronqués à 500 caractères pour limiter la fuite accidentelle d'identifiants en cas d'erreur LinkedIn verbeuse.
- **Stockage au repos** : l'access token vit en clair dans `.env` sur votre poste. Sur un serveur partagé, préférez un coffre-fort (`age`, `sops`, AWS Secrets Manager, HashiCorp Vault) et chargez les variables au démarrage.
- **Rotation** : LinkedIn impose 60 jours. Mettez un rappel ou scriptez un échange `refresh_token` -> `access_token` si votre tier le permet.
- **Paramètre `state` OAuth** : explicité dans la section configuration ; toujours le vérifier au retour pour bloquer les CSRF.
- **HTTPS uniquement** : toutes les URLs LinkedIn utilisées dans le code sont en `https://`. `requests` valide les certificats par défaut (`certifi`), ne désactivez pas cette vérification.
- **Timeout HTTP** : 15 secondes (`HTTP_TIMEOUT_SECONDS`) sur toutes les requêtes sortantes pour éviter les blocages indéfinis.
- **Révocation** : si un token fuite, allez dans l'app LinkedIn -> Auth -> *OAuth 2.0 tools* -> *Revoke*.

### Architecture du code

```text
automate-linkedin-posting/
├─ main.py                          # point d'entrée et menu numérique
├─ libs/
│  ├─ welcome.py                    # bannière et menu CLI
│  ├─ generate_scheduled_post.py    # produit un .docx daté dans scheduled_posts/
│  └─ post_on_linkedin.py           # superviseur APScheduler + appel UGC
├─ requirements.txt                 # dépendances pip
├─ .env.example                     # patron de variables d'environnement
├─ .editorconfig                    # cohérence des éditeurs
├─ .github/workflows/lint.yml       # CI Ruff (lint + format check)
├─ ruff.toml                        # configuration Ruff
├─ SECURITY.md                      # politique de signalement de faille
└─ LICENSE                          # MIT
```

Décisions de design :

- Le **dispatch** dans `main.py` utilise des `if/elif` explicites plutôt qu'un dictionnaire de fonctions : plus lisible pour un débutant, et l'erreur de l'ancienne version (deux entrées pointant vers le même module) ne peut plus se reproduire.
- `_require_env` lève une `RuntimeError` francophone si une variable est absente, plutôt que de laisser tomber un 401 mystérieux plus tard.
- Les en-têtes HTTP sont reconstruits à chaque appel (`_build_headers`) : si vous éditez `.env` à chaud entre deux tics du superviseur, le nouveau token sera utilisé sans redémarrer le processus.
- Le parser de nom de fichier est une regex stricte (`SCHEDULED_FILENAME_RE`) : un fichier mal nommé déclenche un avertissement, pas un crash.

### Tests et qualité

Le dépôt embarque une configuration [Ruff](https://docs.astral.sh/ruff/) et un workflow GitHub Actions qui exécute `ruff check` et `ruff format --check` à chaque push et pull request.

Vérifications locales :

```sh
pip install ruff
ruff check .
ruff format --check .
```

> Lacune assumée : **il n'y a pas (encore) de suite de tests automatisés**. Pistes pour en ajouter :
> - `pytest` + `responses` pour mocker `requests.post` et vérifier le payload UGC.
> - Tests unitaires sur `_parse_scheduled_filename` (cas valides, cas dégénérés).
> - Test d'intégration en *dry-run* (variable d'env `DRY_RUN=1` qui court-circuite l'appel HTTP).
>
> Les contributions en ce sens sont les bienvenues.

### Pannes fréquentes (FAQ)

- **HTTP 401** : token expiré ou mal copié. Régénérez-le.
- **HTTP 403 `ACCESS_DENIED`** : scope manquant. Activez *Share on LinkedIn* dans l'app et redemandez un token avec `scope=w_member_social`.
- **HTTP 422 `Invalid author URN`** : votre `URN` contient `urn:li:person:` ; ne mettez que la partie qui suit.
- **HTTP 429** : rate limit. Le code retente trois fois ; au-delà, attendez le lendemain.
- **`RuntimeError: La variable d'environnement ACCESS_TOKEN est absente`** : le fichier `.env` n'a pas été lu. Vérifiez qu'il est à la racine du dépôt et non dans `libs/`.
- **Le superviseur ne publie jamais** : vérifiez le nom de fichier (regex stricte) et que l'horodatage tombe bien dans une fenêtre couverte par un tic horaire. Lancez `python main.py` puis choix `3` pour forcer un passage manuel.

### Pour aller plus loin

- [LinkedIn Marketing API — Posts](https://learn.microsoft.com/en-us/linkedin/marketing/integrations/community-management/shares/posts-api)
- [LinkedIn — Authorization Code Flow (3-legged OAuth)](https://learn.microsoft.com/en-us/linkedin/shared/authentication/authorization-code-flow)
- [LinkedIn — Permissions et scopes](https://learn.microsoft.com/en-us/linkedin/shared/references/migrations/default-scopes-migration)
- [APScheduler](https://apscheduler.readthedocs.io/en/3.x/)
- [python-docx](https://python-docx.readthedocs.io/)
- [Ruff](https://docs.astral.sh/ruff/)
- [OWASP Top 10](https://owasp.org/Top10/)

### Auteur

**Tansoftware - Tanguy Chénier** - [LinkedIn](https://www.linkedin.com/in/tanguy-chenier) - [Tan-Software](https://github.com/Tan-Software) - [Compte personnel (derniers outils)](https://github.com/tanguychenier) - [tansoftware.com](https://www.tansoftware.com)

### Licence

Distribué sous licence [MIT](LICENSE).

---

## English

A no-frills CLI to:

1. generate a `.docx` post template named with the target publication date and time;
2. run a background watcher that, every hour, scans `scheduled_posts/` and publishes any document whose timestamp falls within plus or minus one hour of *now* on LinkedIn;
3. test that your `ACCESS_TOKEN` and `URN` are valid.

The goal is to author posts in a familiar Word/LibreOffice editor instead of LinkedIn's web textarea, and to time-shift their publication.

### Quick start

```sh
git clone https://github.com/tanguychenier/automate-linkedin-posting.git
cd automate-linkedin-posting
python -m venv .venv && source .venv/bin/activate    # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env                                  # then fill in ACCESS_TOKEN and URN
python main.py
```

You will be prompted to:

- `1` — generate a new `.docx` draft (you pick its publication date/time).
- `2` — launch the background scheduler (publishes drafts as their slot arrives).
- `3` — run a connectivity test against the LinkedIn API.

### Configuration

| Variable | Description |
| --- | --- |
| `ACCESS_TOKEN` | LinkedIn API access token (`w_member_social` scope). |
| `URN` | Member URN of the publishing account (the part after `urn:li:person:`). |

For the full walkthrough (LinkedIn app creation, scopes, OAuth state, URN retrieval, security notes, FAQ), see the [Français](#français) section above — it is the canonical reference.

### Tests and quality

```sh
pip install ruff
ruff check .
ruff format --check .
```

There is no automated test suite yet; this is documented as a gap in the French section.
