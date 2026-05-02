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
7. [Anatomie complète du flow OAuth 2.0 LinkedIn](#anatomie-complète-du-flow-oauth-20-linkedin)
8. [Stockage des secrets au repos](#stockage-des-secrets-au-repos)
9. [Configurer le projet (`.env`)](#configurer-le-projet-env)
10. [Utilisation](#utilisation)
11. [Format des fichiers générés](#format-des-fichiers-générés)
12. [Limites de l'API LinkedIn et back-off](#limites-de-lapi-linkedin-et-back-off)
13. [Idempotence et reprise après crash](#idempotence-et-reprise-après-crash)
14. [Publier des images, vidéos et documents](#publier-des-images-vidéos-et-documents)
15. [Mentions, hashtags et entités enrichies](#mentions-hashtags-et-entités-enrichies)
16. [Multi-comptes et publication d'organisation](#multi-comptes-et-publication-dorganisation)
17. [Logs, journalisation et RGPD](#logs-journalisation-et-rgpd)
18. [Production : remplacer `BlockingScheduler`](#production--remplacer-blockingscheduler)
19. [Sécurité (OWASP-friendly)](#sécurité-owasp-friendly)
20. [Architecture du code](#architecture-du-code)
21. [Tests, typage et qualité](#tests-typage-et-qualité)
22. [Pannes fréquentes (FAQ)](#pannes-fréquentes-faq)
23. [Pour aller plus loin](#pour-aller-plus-loin)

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
- **Access token** : la chaîne secrète (Bearer token) renvoyée par l'OAuth, à mettre dans l'en-tête `Authorization: Bearer <token>` de chaque appel API. Durée de vie : 60 jours (5 184 000 secondes, valeur exacte renvoyée par LinkedIn dans le champ `expires_in`).
- **Refresh token** : un second jeton, à durée de vie plus longue (365 jours), qui permet de redemander un nouvel `access token` *sans* refaire passer l'utilisateur dans l'écran de consentement. **Important** : LinkedIn n'émet **pas** de refresh token pour tous les flows. Seul le flow *3-legged OAuth* (authorization code) en délivre un, **et uniquement** si votre application est inscrite au programme **Marketing Developer Platform** (accès partenaire payant) ou à certains tiers privilégiés. Le flow *2-legged* (client credentials) n'a pas de refresh token. Le bouton **Generate token** des *OAuth 2.0 tools* dans l'app LinkedIn Developer fournit un access token "personnel" sans refresh token associé. Pour un usage individuel, on régénère donc un access token à la main tous les 60 jours.
- **PKCE (Proof Key for Code Exchange, RFC 7636)** : extension d'OAuth qui protège les *public clients* (mobiles, SPA, CLI sans secret côté serveur) en remplaçant la connaissance du `client_secret` par une preuve cryptographique. **LinkedIn ne supporte pas PKCE** : son flow exige obligatoirement le `client_secret`. Cela impose qu'un script comme celui-ci détienne le secret, et donc qu'il soit exécuté depuis un environnement de confiance (poste personnel ou serveur que vous contrôlez), jamais distribué tel quel à un tiers.
- **URN (Uniform Resource Name)** : identifiant stable d'une entité LinkedIn. Pour un membre : `urn:li:person:<ID>`. Pour une organisation : `urn:li:organization:<ID>`. Seul `<ID>` doit être collé dans le `.env`.
- **`.docx parsing`** : extraction du texte d'un fichier Word. Un `.docx` est en réalité une archive ZIP qui contient du XML (norme OpenXML). La bibliothèque `python-docx` ouvre cette archive et expose les paragraphes ; le formatage avancé (gras, listes imbriquées, images inline) n'est **pas** transmis à LinkedIn dans cette version.
- **Rate limit** : quota d'appels API. LinkedIn applique des limites **par utilisateur** *et* **par application** (les deux compteurs s'épuisent indépendamment). Pour la publication UGC, l'ordre de grandeur public est de **150 posts par membre par jour** et plusieurs milliers d'appels par application par jour. Au dépassement, l'API renvoie un HTTP 429 avec un en-tête `Retry-After` (en secondes) qu'il faut respecter avant de retenter.
- **Idempotency key** : mécanisme HTTP qui permet de rejouer une requête sans risquer le doublon. LinkedIn n'expose pas d'en-tête standard `Idempotency-Key` sur l'endpoint UGC, mais le triplet (`author`, contenu, fenêtre temporelle) sert d'invariant côté client.
- **Cron** : convention Unix pour exprimer une planification (`0 * * * *` = toutes les heures pile). Ce projet utilise `APScheduler` (`BlockingScheduler`), une bibliothèque Python qui joue le même rôle dans le processus, sans persistance par défaut.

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

### Anatomie complète du flow OAuth 2.0 LinkedIn

LinkedIn implémente trois flows OAuth 2.0 ; ce projet n'en utilise qu'un, mais il est utile de savoir lesquels existent et lesquels délivrent un refresh token.

| Flow | Acronyme | Refresh token ? | Usage typique |
| --- | --- | --- | --- |
| Authorization Code | 3LO (3-legged) | Oui, si MDP | L'utilisateur clique "Allow" dans son navigateur. Cas du présent projet. |
| Client Credentials | 2LO (2-legged) | **Non** | App-to-app sans utilisateur (ex : signed-in flow). Pas pour publier sur un mur. |
| OpenID Connect | OIDC | Variable | `Sign In with LinkedIn` ; donne `id_token` plus access token. |

#### Diagramme du 3-legged OAuth (cas de ce projet)

```text
   Utilisateur                Navigateur               LinkedIn                Notre script
       |                           |                       |                         |
       |   1. lance script         |                       |                         |
       |-------------------------->|                       |                         |
       |   2. ouvre URL d'autz     |                       |                         |
       |   (response_type=code,    |                       |                         |
       |    state=<random>,        |                       |                         |
       |    scope=w_member_social) |                       |                         |
       |                           |---------------------->|                         |
       |                           |   3. écran "Allow"    |                         |
       |                           |<----------------------|                         |
       |   4. l'utilisateur valide |                       |                         |
       |-------------------------->|                       |                         |
       |                           |   5. redirect vers    |                         |
       |                           |   <REDIRECT_URI>      |                         |
       |                           |   ?code=XYZ           |                         |
       |                           |   &state=<random>     |                         |
       |                           |<----------------------|                         |
       |                           |   6. transmet code    |                         |
       |                           |---------------------------------------------->  |
       |                           |                       |   7. POST              |
       |                           |                       |   /oauth/v2/accessToken|
       |                           |                       |   grant_type=auth_code |
       |                           |                       |   client_secret=...    |
       |                           |                       |<-----------------------|
       |                           |                       |   8. {access_token,    |
       |                           |                       |       refresh_token,   |
       |                           |                       |       expires_in}      |
       |                           |                       |----------------------->|
```

Points critiques côté implémentation :

1. **Vérification du `state`** — au retour, comparer le `state` reçu avec celui envoyé. Refuser sinon (CSRF). Cette vérification n'a de sens que dans un échangeur OAuth complet ; ce projet présume que vous avez déjà effectué l'échange à la main et collé l'access token dans `.env`.
2. **Stockage du `client_secret`** — jamais dans un dépôt public, jamais dans un binaire distribué. Il vit côté serveur ou côté machine de confiance (cf. section *Stockage des secrets au repos*).
3. **Refresh** — si vous avez un refresh token (Marketing Developer Platform) :
   ```sh
   curl -X POST https://www.linkedin.com/oauth/v2/accessToken \
     -d grant_type=refresh_token \
     -d refresh_token=<REFRESH_TOKEN> \
     -d client_id=<CLIENT_ID> \
     -d client_secret=<CLIENT_SECRET>
   ```
   La réponse contient un nouveau `access_token` (60 jours) et, dans les rotations strictes, un nouveau `refresh_token` (auquel cas l'ancien est invalidé immédiatement). Stockez les deux atomiquement.
4. **Échec d'un refresh** — `invalid_grant` peut signifier : refresh token expiré (au-delà de 365 jours), révoqué par l'utilisateur, ou rotation côté LinkedIn. Le seul recours est de refaire un 3LO complet.

#### Pourquoi ce projet ne fait pas le 3LO en interne

Implémenter l'échange d'`authorization_code` exige : un mini-serveur HTTP local pour capter le `?code=` du redirect, un stockage transactionnel des tokens, une logique de retry sur l'endpoint `accessToken`. Pour un utilitaire personnel, l'option A (bouton **Generate token**) couvre 95 % des besoins. Si vous publiez plusieurs fois par mois, scriptez l'échange une fois (avec [Authlib](https://docs.authlib.org/) ou [`requests-oauthlib`](https://requests-oauthlib.readthedocs.io/)), persistez l'access token chiffré (cf. section suivante), et programmez un cron qui le rafraîchit avant les 60 jours.

### Stockage des secrets au repos

L'access token LinkedIn équivaut, pour la durée de sa validité, à un mot de passe : quiconque le récupère peut publier en votre nom (et lire votre profil suivant le scope). Le `client_secret` est encore plus sensible.

**Ce que fait ce projet par défaut** : `python-dotenv` lit un fichier `.env` en clair sur le disque. C'est acceptable sur un poste personnel chiffré (BitLocker, FileVault, LUKS) avec un compte utilisateur unique ; ce ne l'est pas sur un serveur partagé.

**Niveaux de sécurité, du plus faible au plus fort :**

| Niveau | Mécanisme | Quand l'utiliser |
| --- | --- | --- |
| 0 | `.env` en clair (par défaut ici) | Poste perso chiffré, mono-utilisateur. |
| 1 | Variables d'environnement injectées par un superviseur (systemd `EnvironmentFile=`, Docker secrets) | Serveur dédié sans accès tiers. |
| 2 | OS keyring : `keyring` (Python) délègue à Windows Credential Manager, macOS Keychain, ou Secret Service (GNOME / KDE) sur Linux. | Postes multi-utilisateurs. Coffre déverrouillé par la session. |
| 3 | Coffre chiffré applicatif : [`age`](https://github.com/FiloSottile/age), [`sops`](https://github.com/getsops/sops) avec une clé GPG / KMS. | CI/CD, équipes, dépôts privés contenant les secrets chiffrés. |
| 4 | Coffre managé : [HashiCorp Vault](https://www.vaultproject.io/), AWS Secrets Manager, Azure Key Vault, Google Secret Manager. | Production, audit, rotation automatisée. |

**Exemple : passer du niveau 0 au niveau 2** (OS keyring) en quelques lignes :

```python
import keyring  # pip install keyring

SERVICE = "automate-linkedin-posting"

# Stockage initial (à faire une seule fois, depuis un REPL) :
# keyring.set_password(SERVICE, "ACCESS_TOKEN", "AQXa...")
# keyring.set_password(SERVICE, "URN", "abc123XYZ")

def _require_secret(name: str) -> str:
    value = keyring.get_password(SERVICE, name)
    if not value:
        raise RuntimeError(f"Secret {name} introuvable dans le keyring.")
    return value
```

Remplacez `os.getenv("ACCESS_TOKEN")` par `_require_secret("ACCESS_TOKEN")` et le token cesse d'être lisible en clair sur le disque.

**Rotation** : tous les 60 jours pour l'access token. Mettez un rappel dans votre agenda, ou scriptez la rotation si vous avez un refresh token (cf. section précédente). Ne renommez **jamais** un fichier `.env` en `.env.old` — il restera dans `git status` et un `git add .` malheureux le commitera.

**En cas de fuite avérée** : (1) onglet Auth -> *OAuth 2.0 tools* -> *Revoke* immédiatement ; (2) régénérer un token ; (3) inspecter `git log --all -- '.env'` et `git rev-list --all | xargs git grep '<début_du_token>'` pour vérifier qu'aucun commit ne le contient ; (4) si le token est dans l'historique, réécrire l'historique avec [`git filter-repo`](https://github.com/newren/git-filter-repo) puis `git push --force` (et prévenir tous les contributeurs).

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

### Limites de l'API LinkedIn et back-off

| Limite | Valeur indicative | Comportement du code |
| --- | --- | --- |
| Caractères du `shareCommentary` | 3000 | Le code refuse l'envoi et journalise un message rouge. |
| Posts par membre par jour | environ 150 (UGC) | HTTP 429 ; le code retente trois fois avec 5 secondes de back-off fixe. |
| Posts par application par jour | plusieurs milliers (variable selon le tier) | Compteur indépendant du précédent ; tomber sur cette limite signifie souvent que vous avez plusieurs membres derrière la même app. |
| Durée de vie de l'access token | 60 jours (`expires_in: 5184000`) | Régénérez-le manuellement (Option A ci-dessus) ou, si vous y avez droit, utilisez le refresh token. |
| Durée de vie du refresh token | 365 jours (`refresh_token_expires_in: 31536000`) | Au-delà, refaire un 3LO complet. |
| Visibilité du post | `CONNECTIONS` (codé en dur) | Modifiable dans `libs/post_on_linkedin.py` (`MemberNetworkVisibility`). Valeurs : `PUBLIC` ou `CONNECTIONS`. |
| Médias (images, vidéos) | upload en 3 étapes via `assets API` | Non implémenté ici : la version actuelle n'envoie que du texte. Voir section *Publier des images*. |
| Markdown | non supporté | LinkedIn n'interprète pas le Markdown ; les sauts de ligne `\n` sont préservés. |

#### Stratégie de back-off recommandée

Le code actuel implémente un back-off **fixe** (5 secondes par tentative, 3 tentatives). C'est suffisant pour des incidents passagers mais sous-optimal sur deux points :

1. **`Retry-After`** — quand LinkedIn renvoie `HTTP 429` ou `503`, l'en-tête `Retry-After` (en secondes) indique exactement combien de temps patienter. Ignorer cet en-tête garantit de retomber sur 429 quasi-immédiatement.
2. **Exponentiel jitté** — la bonne pratique IETF (RFC 7231 § 7.1.3 et la doc AWS *Exponential Backoff and Jitter*) est `delay = min(cap, base * 2**attempt) + random_jitter` pour éviter les *thundering herds*.

Patch suggéré pour `_send_with_retries` (à ajouter dans `libs/post_on_linkedin.py`) :

```python
import random, time

def _retry_delay(attempt: int, response) -> float:
    # 1. respect explicit Retry-After header if present
    retry_after = response.headers.get("Retry-After") if response is not None else None
    if retry_after is not None:
        try:
            return float(retry_after)
        except ValueError:
            pass  # date-format Retry-After ignored for brevity
    # 2. fall back to exponential back-off with jitter
    base, cap = 1.0, 60.0
    return min(cap, base * (2 ** (attempt - 1))) + random.uniform(0, 1)
```

Le tableau ci-dessous récapitule la sémantique attendue par code HTTP :

| Code | Cause typique | Action |
| --- | --- | --- |
| 201 | Post créé | Lire `x-restli-id` ; succès. |
| 400 | Payload mal formé | Ne pas retenter ; corriger le code. |
| 401 | Token invalide / expiré | Ne pas retenter ; régénérer le token. |
| 403 | Scope insuffisant | Ne pas retenter ; ajouter `w_member_social`. |
| 422 | URN invalide ou contenu rejeté | Ne pas retenter ; corriger les données. |
| 429 | Rate limit dépassé | Lire `Retry-After`, dormir, retenter (max 3 fois). |
| 5xx | Incident LinkedIn | Back-off exponentiel jitté, max 3 tentatives. |

### Idempotence et reprise après crash

LinkedIn n'expose pas d'en-tête `Idempotency-Key` standardisé sur l'endpoint UGC. Conséquence : si votre script crashe **après** que LinkedIn ait reçu la requête mais **avant** d'avoir vu la réponse 201, et qu'il redémarre dans la fenêtre horaire du post, il **republiera le même contenu**. C'est exactement le scénario de votre superviseur : il ne supprime pas le `.docx` après publication.

#### Trois mécanismes pour s'en prémunir

**1. Marquer le fichier comme posté (méthode locale, simple).**
Renommer le fichier après un 201 :

```python
from pathlib import Path

def _mark_as_posted(path: str) -> None:
    posted_dir = Path("scheduled_posts/posted")
    posted_dir.mkdir(exist_ok=True)
    Path(path).rename(posted_dir / Path(path).name)
```

À appeler après `if response.status_code == 201:`. Le superviseur ne re-listera plus ce fichier, même au prochain tic d'horloge.

**2. Journal d'idempotence sur disque (méthode locale, robuste).**
Conserver un fichier `posted.json` qui mappe `nom_de_fichier -> {posted_at, post_id}`. Avant de poster, vérifier la présence de l'entrée. Atomique via `os.replace()` après `tempfile.NamedTemporaryFile()`.

**3. Vérification côté API (méthode défensive, plus coûteuse).**
LinkedIn permet de lister les UGC posts d'un auteur via `GET /v2/ugcPosts?q=authors&authors=List(<URN_ENCODE>)`. En cas de doute, requêter avant de poster et chercher un `shareCommentary.text` identique récent. Plus lent (un appel de plus par publication) mais immunise contre une corruption du journal local.

#### Recommandation

Pour ce projet : ajoutez la méthode 1 (renommer après succès). C'est dix lignes de code pour la garantie *au-plus-une-fois* dans le cas heureux ; en cas de crash *exact* entre 201 et le `rename`, vous retombez sur le scénario de duplication mais l'écart de probabilité est minuscule comparé au gain.

#### Ce que `lifecycleState` n'apporte pas

Le payload UGC envoie déjà `"lifecycleState": "PUBLISHED"`. Cela demande à LinkedIn de publier le post immédiatement (par opposition à `DRAFT`, réservé à certains scénarios marketing). **Ce champ n'est pas un mécanisme d'idempotence** : passer `PUBLISHED` n'empêche pas le doublon, il ne fait que choisir l'état initial du post.

### Publier des images, vidéos et documents

La version actuelle de ce projet ne publie que du texte (`shareMediaCategory: NONE`). Beaucoup de tutoriels LinkedIn s'arrêtent là. Pour aller plus loin, voici la procédure officielle en **trois étapes** (registre, upload, attache).

#### 1. Enregistrer l'upload

```http
POST https://api.linkedin.com/v2/assets?action=registerUpload
Authorization: Bearer <ACCESS_TOKEN>
Content-Type: application/json

{
  "registerUploadRequest": {
    "recipes": ["urn:li:digitalmediaRecipe:feedshare-image"],
    "owner": "urn:li:person:<URN>",
    "serviceRelationships": [
      {
        "relationshipType": "OWNER",
        "identifier": "urn:li:userGeneratedContent"
      }
    ]
  }
}
```

Réponse :

```json
{
  "value": {
    "uploadMechanism": {
      "com.linkedin.digitalmedia.uploading.MediaUploadHttpRequest": {
        "uploadUrl": "https://api.linkedin.com/mediaUpload/...",
        "headers": {}
      }
    },
    "asset": "urn:li:digitalmediaAsset:C5400AQ...",
    "mediaArtifact": "urn:li:digitalmediaMediaArtifact:..."
  }
}
```

Conservez `uploadUrl` et `asset`.

#### 2. Uploader le binaire

```http
PUT <uploadUrl>
Authorization: Bearer <ACCESS_TOKEN>
Content-Type: application/octet-stream

<bytes du fichier>
```

Pour une vidéo, utiliser `urn:li:digitalmediaRecipe:feedshare-video`. Pour un document PDF, `urn:li:digitalmediaRecipe:document`. Pour les vidéos lourdes, LinkedIn impose un upload **multipart** : la réponse de registre contient alors une liste de `partUploadUrls` à appeler en `PUT` chacun, puis un `POST` final `?action=completeMultiPartUpload`.

#### 3. Attacher l'asset au post UGC

Le payload UGC change : `shareMediaCategory` passe à `IMAGE` (ou `VIDEO`, `ARTICLE`), et le tableau `media` référence l'asset URN obtenu à l'étape 1.

```json
{
  "author": "urn:li:person:<URN>",
  "lifecycleState": "PUBLISHED",
  "specificContent": {
    "com.linkedin.ugc.ShareContent": {
      "shareCommentary": { "text": "Mon texte de post" },
      "shareMediaCategory": "IMAGE",
      "media": [
        {
          "status": "READY",
          "description": { "text": "Légende de l'image (alt-text)" },
          "media": "urn:li:digitalmediaAsset:C5400AQ...",
          "title": { "text": "Titre" }
        }
      ]
    }
  },
  "visibility": { "com.linkedin.ugc.MemberNetworkVisibility": "CONNECTIONS" }
}
```

#### Pièges courants

- **Ordre des étapes** : ne pas lancer la requête UGC tant que le `PUT` n'a pas renvoyé un 201/204. L'asset n'est pas indexé immédiatement.
- **Latence d'indexation** : LinkedIn peut renvoyer 422 `Asset not ready` si vous attachez trop vite. Pour un usage simple, attendez 1-2 secondes ; pour un usage robuste, polling sur `GET /v2/assets/<URN>` jusqu'à `recipes.status == AVAILABLE`.
- **Taille maximale** : 100 Mo pour une image (selon les recipes), plusieurs Go pour une vidéo.
- **Formats** : PNG, JPEG, GIF non animé pour `feedshare-image`. Pas de WebP.

### Mentions, hashtags et entités enrichies

LinkedIn supporte des "tags" structurés à l'intérieur du `shareCommentary` via la syntaxe `attributes` du protocole *Restli*. Sans ces attributs, vos `@nom` ne sont qu'une chaîne de caractères, pas un lien cliquable vers le profil.

#### Hashtags

Deux options :

**Option simple — détection automatique.** Tapez `#bonjour` dans le texte, LinkedIn le transforme en lien cliquable côté affichage. Aucune action côté API.

**Option explicite — hashtag URN.** LinkedIn assigne un URN à chaque hashtag (`urn:li:hashtag:<id>`) que vous pouvez lier explicitement, utile pour les analytics. Le payload devient :

```json
{
  "shareCommentary": {
    "text": "Nouvelle release ! #python #devops",
    "attributes": [
      {
        "start": 18,
        "length": 7,
        "value": { "com.linkedin.common.HashtagAttributedEntity": { "hashtag": "urn:li:hashtag:<id_python>" } }
      },
      {
        "start": 26,
        "length": 7,
        "value": { "com.linkedin.common.HashtagAttributedEntity": { "hashtag": "urn:li:hashtag:<id_devops>" } }
      }
    ]
  }
}
```

`start` et `length` se comptent en **codepoints UTF-16** (pas en octets). Pour Python, l'astuce :

```python
def utf16_offsets(text: str, substring: str) -> tuple[int, int]:
    idx = text.index(substring)
    start = len(text[:idx].encode("utf-16-le")) // 2
    length = len(substring.encode("utf-16-le")) // 2
    return start, length
```

#### Mentions de membres ou d'entreprises

Même principe avec `MemberAttributedEntity` ou `CompanyAttributedEntity` :

```json
{
  "start": 0,
  "length": 12,
  "value": {
    "com.linkedin.common.MemberAttributedEntity": {
      "member": "urn:li:person:abc123XYZ"
    }
  }
}
```

Le texte affiché correspond à la sous-chaîne de `shareCommentary.text` ; LinkedIn s'occupe d'y poser le lien. **Limitation** : vous devez **connaître l'URN** de la personne mentionnée. L'endpoint `/v2/peopleSearch` n'est ouvert qu'aux apps Marketing Developer Platform ; pour un usage personnel, il faut copier l'URN à la main depuis l'URL `/in/<vanity>/` via `/v2/people/(vanityName=<vanity>)`.

Cette fonctionnalité **n'est pas implémentée dans le code actuel**, par souci de simplicité. Une PR qui parserait des marqueurs `[@vanity]` dans le `.docx` et résoudrait les URN au moment du post est la bonne extension à proposer.

### Multi-comptes et publication d'organisation

Le code actuel lit **un seul** `URN` et **un seul** `ACCESS_TOKEN` dans `.env`. Trois variantes courantes méritent d'être documentées.

#### 1. Plusieurs comptes membres

Modifier `_require_env("ACCESS_TOKEN")` pour accepter un suffixe d'identifiant : `ACCESS_TOKEN_PERSO`, `ACCESS_TOKEN_PRO`, etc. Passer le bon préfixe en argument CLI ou dériver du nom du fichier `.docx` (par exemple `___PERSO___24_05_2026__09_30.docx`). Chaque compte LinkedIn doit avoir consenti séparément.

#### 2. Publication sur la page entreprise

L'auteur n'est plus `urn:li:person:<ID>` mais `urn:li:organization:<ID>`. Le scope nécessaire devient `w_organization_social` (ou `w_member_social` *plus* `rw_organization_admin` pour la posture admin), et l'utilisateur qui consent doit être **administrateur** de la page.

```python
def _author_urn(account: str) -> str:
    if account.startswith("org:"):
        return f"urn:li:organization:{account[4:]}"
    return f"urn:li:person:{account}"
```

#### 3. Multi-tenant SaaS

Pour exposer ce script comme un service à plusieurs clients : sortir les tokens du `.env` vers une base (PostgreSQL chiffré au repos, ou DynamoDB / Firestore avec KMS), associer chaque token à un `tenant_id`, et cycler les rotations au sein d'un worker dédié. Hors scope de ce dépôt, mais voilà la direction.

### Logs, journalisation et RGPD

#### Ce que ce code journalise aujourd'hui

- Le **nom de fichier** du `.docx` traité (chemin local).
- Le **statut HTTP** des appels LinkedIn et le **corps de réponse tronqué à 500 caractères**.
- L'**identifiant du post LinkedIn** (`x-restli-id`) en cas de succès.
- Les **erreurs réseau** (timeout, DNS, TLS) avec leur message.

#### Ce qu'il ne journalise jamais

- L'`Authorization: Bearer ...` : ni dans `print`, ni dans le `logging`. Vérifié par grep dans `libs/post_on_linkedin.py`.
- Le contenu **complet** du post lui-même n'est pas affiché en stdout (seul le statut l'est) ; il transite uniquement vers l'API LinkedIn.

#### Implications RGPD

L'outil traite des **données personnelles** au sens du RGPD (article 4) dès lors qu'un post mentionne un tiers identifiable. Si vous l'utilisez pour vous-même, le traitement est domestique (article 2 §2 c) et exclu du champ d'application. Dès que vous publiez **pour le compte d'un tiers** (clients, employeur), vous devenez *responsable de traitement* ou *sous-traitant*, ce qui implique :

- **Base légale** : consentement explicite ou intérêt légitime documenté.
- **Minimisation** : ne loguer que ce qui est strictement utile au débogage. Pas d'export de la base de tokens dans Slack, par exemple.
- **Durée de conservation** : les `.docx` postés contiennent vos textes ; définissez une politique (ex : suppression au bout de 90 jours par cron).
- **Droit d'accès / effacement** : si l'auteur du post change d'avis, vous devez pouvoir retirer le post via `DELETE /v2/ugcPosts/<urn-encoded>` *et* purger le `.docx` source.

Le projet n'a pas de mode **DEBUG** verbeux par défaut. Si vous activez `logging.getLogger().setLevel(logging.DEBUG)`, vérifiez que `requests` ne loggue pas l'intégralité du body (filtre via `logging.Filter` au besoin).

#### Pas de webhook côté LinkedIn

LinkedIn **n'expose pas** de webhook *outbound* qui notifierait votre serveur après publication réussie. L'unique signal de succès reste le code HTTP 201 retourné synchroment à votre `POST /v2/ugcPosts`. Pour une "double confirmation", la seule voie est de re-lire le post via `GET /v2/ugcPosts/<urn-encoded>` après quelques secondes ; mais comme l'écriture est synchrone, ce surplus n'apporte rien à un cas d'usage standard.

### Production : remplacer `BlockingScheduler`

`APScheduler.BlockingScheduler` est délibérément **simple** : un seul process, un seul thread, pas de persistance, pas de reprise automatique. C'est parfait pour un poste personnel ; c'est un piège en production.

#### Limites concrètes

| Limite | Conséquence |
| --- | --- |
| Pas de persistance | Si le process crashe, les jobs *programmés en mémoire* sont perdus. Ici ils sont relus depuis le disque, donc OK ; mais une stratégie *cron-in-memory* plus complexe ne survivrait pas à un kill -9. |
| Mono-process | Un coup de stack overflow Python tue l'ordonnanceur ET les jobs. |
| Pas de leader election | Si vous lancez deux instances "pour la haute dispo", elles publieront chacune le post. Doublon garanti. |
| Pas de backfill | Si la machine est éteinte au moment du tic, le post **n'est pas** rattrapé au démarrage suivant. |

#### Trois architectures alternatives

**1. systemd timer (Linux, le plus simple).**

```ini
# /etc/systemd/system/lk-post.service
[Service]
Type=oneshot
WorkingDirectory=/opt/automate-linkedin-posting
EnvironmentFile=/etc/automate-linkedin-posting.env
ExecStart=/opt/automate-linkedin-posting/.venv/bin/python -c "from libs.post_on_linkedin import check_documents_every_hour; check_documents_every_hour()"

# /etc/systemd/system/lk-post.timer
[Timer]
OnCalendar=hourly
Persistent=true   # Persistent=true rattrape les exécutions manquées après reboot
Unit=lk-post.service

[Install]
WantedBy=timers.target
```

`Persistent=true` traite directement le grief "machine éteinte au tic". Logs natifs via `journalctl -u lk-post.service`.

**2. cron (Linux/macOS, encore plus simple).**

```cron
0 * * * * cd /opt/automate-linkedin-posting && /opt/automate-linkedin-posting/.venv/bin/python -m libs.post_on_linkedin >> /var/log/lk-post.log 2>&1
```

(Il faut alors exposer un point d'entrée `__main__` dans `libs/post_on_linkedin.py`.)

**3. APScheduler avec persistance (Python natif, multi-plateforme).**

```python
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.jobstores.sqlalchemy import SQLAlchemyJobStore

scheduler = BackgroundScheduler(
    jobstores={"default": SQLAlchemyJobStore(url="sqlite:///jobs.sqlite")},
)
scheduler.add_job(check_documents_every_hour, "interval", hours=1, id="lk-post", replace_existing=True)
scheduler.start()
```

La SQLite stocke l'état des jobs ; un redémarrage les retrouve. Pour la haute dispo, basculer le `jobstore` sur PostgreSQL avec un `SELECT FOR UPDATE` qui sert de mutex.

#### Quand chacune est pertinente

- Cas perso, "j'oublie pas mon laptop allumé une heure" : `BlockingScheduler` (le code actuel).
- Cas perso, "VPS perso allumé 24/7" : systemd timer.
- Cas équipe, "plusieurs comptes, monitoring centralisé" : APScheduler persistant ou Airflow / Prefect / Dagster.



### Sécurité (OWASP-friendly)

- **Secrets jamais versionnés** : `.env` est dans `.gitignore`. `.env.example` ne contient que des placeholders.
- **Pas de log du token** : le code ne journalise jamais l'en-tête `Authorization`. Les corps de réponse sont tronqués à 500 caractères pour limiter la fuite accidentelle d'identifiants en cas d'erreur LinkedIn verbeuse.
- **Stockage au repos** : l'access token vit en clair dans `.env` sur votre poste. Sur un serveur partagé, préférez un coffre-fort (`age`, `sops`, AWS Secrets Manager, HashiCorp Vault) et chargez les variables au démarrage. Voir la section *Stockage des secrets au repos* pour les niveaux 0 à 4.
- **Rotation** : LinkedIn impose 60 jours. Mettez un rappel ou scriptez un échange `refresh_token` -> `access_token` si votre tier le permet.
- **Paramètre `state` OAuth** : explicité dans la section configuration ; toujours le vérifier au retour pour bloquer les CSRF.
- **HTTPS uniquement** : toutes les URLs LinkedIn utilisées dans le code sont en `https://`. `requests` valide les certificats par défaut (`certifi`), ne désactivez pas cette vérification.
- **Timeout HTTP** : 15 secondes (`HTTP_TIMEOUT_SECONDS`) sur toutes les requêtes sortantes pour éviter les blocages indéfinis.
- **Révocation** : si un token fuite, allez dans l'app LinkedIn -> Auth -> *OAuth 2.0 tools* -> *Revoke*.

#### Revue de surface d'attaque du code

Quatre familles de vulnérabilités à examiner pour tout code qui parse des fichiers et appelle une API.

**1. Command injection.**
Aucun `subprocess`, `os.system`, `shell=True` n'est utilisé. Le code reste 100 % en Python pur et `requests`. Pas de risque dans la version actuelle. Si vous ajoutez un appel à `pandoc` ou `libreoffice --convert-to` pour gérer d'autres formats, **n'utilisez jamais** `shell=True` et passez les arguments en liste.

**2. Path traversal.**
`generate_scheduled_post.generate_initial_docx` construit le chemin via `Path("./scheduled_posts") / f"___{document_formated_name}.docx"`. La portion `document_formated_name` provient des entrées utilisateur `input_date` et `input_hour`, qui passent par `datetime.strptime(...)` — donc validées contre des formats stricts (`%d-%m-%Y` et `%H:%M`). Un attaquant ne peut pas y glisser `../../etc/passwd` car la regex de format aurait rejeté l'entrée. **Néanmoins**, par défense en profondeur :

```python
from pathlib import Path

def _safe_join(root: Path, name: str) -> Path:
    candidate = (root / name).resolve()
    if not str(candidate).startswith(str(root.resolve())):
        raise ValueError("Chemin hors du dossier autorisé")
    return candidate
```

À considérer si vous laissez l'utilisateur fournir un chemin de `.docx` arbitraire (ex : option `--input`).

**3. SSRF (Server-Side Request Forgery).**
Le code n'effectue **qu'un seul** appel HTTP : `https://api.linkedin.com/v2/ugcPosts`, URL **codée en dur**. Pas de SSRF possible dans la version actuelle. Si vous ajoutez la fonctionnalité *image upload*, l'`uploadUrl` retourné par LinkedIn devra être validé : refuser tout schéma autre que `https://` et tout host hors du domaine `*.linkedin.com` / `*.licdn.com`.

```python
from urllib.parse import urlparse

ALLOWED_HOSTS = {"api.linkedin.com", "media.licdn.com"}

def _check_upload_url(url: str) -> None:
    parsed = urlparse(url)
    if parsed.scheme != "https" or parsed.hostname not in ALLOWED_HOSTS:
        raise ValueError(f"URL d'upload non autorisée : {url!r}")
```

**4. Désérialisation et XML XXE.**
`python-docx` repose sur `lxml`. Par défaut, `lxml` désactive **l'expansion d'entités externes** (XXE). Néanmoins, ouvrir un `.docx` venant d'une source non fiable reste risqué (zip-bomb, fichiers manipulés). Comme dans ce projet les `.docx` sont écrits par l'utilisateur lui-même, le risque est nul.

#### Modèle de menace synthétique

| Menace | Attaque | Atténuation actuelle | Reste à faire |
| --- | --- | --- | --- |
| Vol de token sur le disque | Lecture de `.env` par un autre user | Permissions fichier OS, pas de log | Migrer vers OS keyring (cf. niveau 2) |
| Vol de token en mémoire | Process dump | Aucune | Hors scope d'un script Python (impose CFFI / mlock) |
| MITM sur l'API | DNS spoof + faux certificat | TLS via `certifi` | Pinning de certificat optionnel |
| Doublon de post | Crash entre 201 et marquage local | Aucun | Cf. section *Idempotence* |
| Fuite via logs | Token affiché par erreur | Aucun log de l'`Authorization` | Filtre `logging` automatisé |
| Replay de requête | Rejouer un payload signé | Sans objet (Bearer, pas HMAC) | N/A |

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

### Tests, typage et qualité

Le dépôt embarque une configuration [Ruff](https://docs.astral.sh/ruff/) et un workflow GitHub Actions qui exécute `ruff check` et `ruff format --check` à chaque push et pull request.

Vérifications locales :

```sh
pip install ruff
ruff check .
ruff format --check .
```

#### Lacune assumée : pas de suite de tests automatisés

Le code n'est pas couvert par des tests unitaires. C'est la lacune principale du projet. Voici une feuille de route concrète et chiffrable.

**Stack recommandée :** `pytest` + `pytest-cov` + [`responses`](https://github.com/getsentry/responses) (ou `respx` pour `httpx`). Cible : ≥ 80 % de couverture sur `libs/`.

**Test 1 — parser de nom de fichier (pur, rapide).**

```python
import pytest
from libs.post_on_linkedin import _parse_scheduled_filename

@pytest.mark.parametrize("name,expected_year,expected_hour", [
    ("./scheduled_posts/___24_05_2026__09_30.docx", 2026, 9),
    ("scheduled_posts/___01_01_2030__00_00.docx",   2030, 0),
])
def test_filename_ok(name, expected_year, expected_hour):
    dt = _parse_scheduled_filename(name)
    assert dt is not None
    assert dt.year == expected_year and dt.hour == expected_hour

@pytest.mark.parametrize("bad_name", [
    "lecture-future.docx",
    "___32_13_2026__25_61.docx",   # valeurs hors plage
    "___24_5_2026__9_30.docx",     # padding manquant
])
def test_filename_ko(bad_name):
    assert _parse_scheduled_filename(bad_name) is None
```

**Test 2 — payload UGC (mock HTTP).**

```python
import os, responses
from libs.post_on_linkedin import send_to_linkedin_api

@responses.activate
def test_post_payload_shape(monkeypatch):
    monkeypatch.setenv("ACCESS_TOKEN", "fake")
    monkeypatch.setenv("URN", "user42")
    responses.add(
        responses.POST, "https://api.linkedin.com/v2/ugcPosts",
        status=201, headers={"x-restli-id": "urn:li:share:1234"},
    )
    assert send_to_linkedin_api("hello") is True
    body = responses.calls[0].request.body
    assert b'"author": "urn:li:person:user42"' in body
    assert b'"lifecycleState": "PUBLISHED"' in body
```

**Test 3 — gestion du 429 avec `Retry-After`.**

```python
@responses.activate
def test_429_retries(monkeypatch):
    monkeypatch.setenv("ACCESS_TOKEN", "fake"); monkeypatch.setenv("URN", "u")
    responses.add(responses.POST, "https://api.linkedin.com/v2/ugcPosts",
                  status=429, headers={"Retry-After": "1"})
    responses.add(responses.POST, "https://api.linkedin.com/v2/ugcPosts",
                  status=429, headers={"Retry-After": "1"})
    responses.add(responses.POST, "https://api.linkedin.com/v2/ugcPosts",
                  status=201, headers={"x-restli-id": "ok"})
    assert send_to_linkedin_api("retry me") is True
    assert len(responses.calls) == 3
```

**Test 4 — refus quand le texte dépasse 3000 caractères.**
Vérifier qu'aucun appel HTTP n'est émis (`responses.calls` vide).

**Test 5 — dry-run d'intégration.**
Ajouter une variable `DRY_RUN=1` dans le code qui logue le payload et retourne `True` sans appeler l'API. Utile pour valider l'enchaînement complet en CI sans secret.

#### Type checking

Activer `mypy --strict` (ou `pyright`) révèle plusieurs imprécisions dans le code actuel :

```sh
pip install mypy
mypy --strict libs/ main.py
```

À corriger dans l'ordre :

1. **`get_document(filename: str)`** : le retour `str` est correct mais `filename` devrait être `str | os.PathLike[str]` puisque `glob.glob()` retourne `str` mais `Path` est plus propre côté appelant.
2. **`scheduled_document_date in time_range`** : `DateTimeRange.__contains__` n'est pas annoté ; `mypy --strict` proteste. Encapsuler dans une fonction annotée ou utiliser `time_range.is_intersection(...)`.
3. **`response.text[:500]`** : `response.text` peut être `None` côté typeshed strict ; `requests` garantit `str` à l'usage, mais ajouter `cast(str, ...)` rassure le checker.
4. **`docx.Document` retour** : python-docx n'a pas de stubs officiels. Solution : `pip install types-python-docx` (community) ou ajouter `[[tool.mypy.overrides]] module = "docx"; ignore_missing_imports = true` dans `pyproject.toml`.

Un fichier `pyproject.toml` minimal pour mypy strict :

```toml
[tool.mypy]
strict = true
python_version = "3.10"
files = ["libs", "main.py"]

[[tool.mypy.overrides]]
module = ["docx", "datetimerange", "apscheduler.*", "termcolor"]
ignore_missing_imports = true
```

#### Workflow GitHub Actions enrichi

Ajouter dans `.github/workflows/lint.yml` (ou un nouveau `tests.yml`) :

```yaml
- name: Run pytest
  run: |
    pip install pytest pytest-cov responses
    pytest --cov=libs --cov-report=term-missing --cov-fail-under=80

- name: Run mypy
  run: |
    pip install mypy
    mypy --strict libs/ main.py
```

> Lacune assumée : **il n'y a pas (encore) de suite de tests automatisés**. Les contributions ajoutant les cinq tests ci-dessus sont les bienvenues et triviales à intégrer.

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
