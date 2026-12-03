# Mettre MonResto+ en ligne

## 1. À décider avant
- **Internet au restaurant** : en ligne, chaque vente passe par le serveur. Prévoyez une connexion de secours (partage 4G) : sans internet, on ne peut pas encaisser. La version locale (`start.bat`) reste possible comme solution de repli.
- **Un seul serveur** : l'application utilise une base SQLite (un fichier). Elle tourne sur une seule machine avec un disque persistant. C'est largement suffisant pour un bar / restaurant / glacier.

## 2. Hébergement recommandé
**Un petit serveur privé virtuel (VPS) en Europe (Paris ou Francfort)** : 1 processeur, 1 à 2 Go de mémoire et 20 Go de disque suffisent.
Fournisseurs courants : Hetzner, OVHcloud, Scaleway, DigitalOcean, Contabo (comparez les tarifs du moment).
Alternative sans gérer de serveur : Railway, Render ou Fly.io, **avec un volume persistant monté sur `/data`** (variable `DATA_DIR=/data`) et une seule instance. Vérifiez le prix du disque persistant.
À éviter : les hébergements « fonctions » sans disque (la base serait perdue).

## 3. Nom de domaine
Achetez un nom de domaine (.ci ou .com) puis créez un enregistrement DNS **A** vers l'adresse IP du serveur. Le HTTPS est ensuite automatique (Caddy + Let's Encrypt).

## 4. Installation sur le VPS (Ubuntu + Docker)
```bash
# sur le serveur (connexion SSH)
curl -fsSL https://get.docker.com | sh
ufw allow OpenSSH && ufw allow 80 && ufw allow 443 && ufw enable

# depuis votre ordinateur : envoyer le projet
scp monresto-plus.zip root@IP_DU_SERVEUR:~

# sur le serveur
apt install -y unzip && unzip monresto-plus.zip && cd monresto-plus
cp .env.example .env && nano .env        # DOMAIN, ADMIN_USERNAME, ADMIN_PASSWORD
docker compose up -d --build
docker compose logs -f app               # attendre « MonResto+ -> ... (production) »
```
Ouvrez `https://votre-domaine`. Connectez-vous avec `ADMIN_USERNAME` / `ADMIN_PASSWORD` : l'application demande aussitôt un **nouveau mot de passe personnel**.
En production, **aucun compte ni produit de démonstration n'est créé**. Ensuite : Gestion → Utilisateurs (créer les caissiers et leurs activités), puis Import produits.
Si `ADMIN_PASSWORD` est vide, un mot de passe est généré et affiché dans les journaux (`docker compose logs app`).

## 5. Sauvegardes
- **Automatiques** : chaque nuit (heure `BACKUP_HOUR`, UTC = Abidjan), dans le volume de données ; les `BACKUP_KEEP` dernières sont gardées.
- **À la demande** : Gestion → Sauvegardes → « Créer et télécharger ».
- **Hors du serveur (indispensable)** : téléchargez une copie chaque semaine, ou activez les sauvegardes/instantanés du fournisseur. Exemple de copie automatique depuis votre PC ou un autre serveur :
  `scp root@IP:/var/lib/docker/volumes/monresto-plus_monresto-data/_data/backups/resto-*.db ./sauvegardes/`
- **Restaurer** : `docker compose stop app`, remplacer `resto.db` du volume par la sauvegarde choisie (même dossier `_data`), supprimer `resto.db-wal` et `resto.db-shm`, puis `docker compose start app`.

## 6. Mises à jour
Envoyez le nouveau zip, remplacez les fichiers (gardez `.env`), puis `docker compose up -d --build`. Les données restent dans le volume ; une migration éventuelle crée d'abord une copie de sécurité.

## 7. Sécurité : liste de contrôle
- Mots de passe personnels pour chacun (l'application l'impose à la première connexion d'un compte créé ou réinitialisé).
- Connexion SSH par clé, pare-feu ouvert uniquement sur 22, 80 et 443, mises à jour du système régulières.
- Ne partagez jamais le fichier `.env`.
- Limite d'essais de connexion intégrée : 8 échecs, blocage 15 minutes. Les sessions durent `SESSION_HOURS` heures.
- Surveillance : un service comme UptimeRobot peut interroger `https://votre-domaine/healthz`.

## 8. Sans Docker (Node + Caddy)
Installez Node.js 22+ et Caddy, copiez le projet dans `/opt/monresto`, `npm install --omit=dev`, copiez `deploy/monresto.service` dans `/etc/systemd/system/`, puis `systemctl enable --now monresto`. Dans le Caddyfile : `votre-domaine { reverse_proxy 127.0.0.1:3000 { flush_interval -1 } }`.

## Variables d'environnement
| Variable | Rôle | Défaut |
|---|---|---|
| `NODE_ENV=production` | mode production (pas de données de démo) | — |
| `DATA_DIR` | dossier de la base et des sauvegardes | dossier de l'application |
| `PORT`, `HOST` | port et adresse d'écoute | 3000, 0.0.0.0 |
| `ADMIN_USERNAME`, `ADMIN_PASSWORD` | premier compte gérant | admin, mot de passe généré |
| `BACKUP_KEEP`, `BACKUP_HOUR` | copies conservées (0 = aucune), heure UTC | 14, 3 |
| `SESSION_HOURS` | durée d'une connexion | 12 |
| `COOKIE_SECURE=1` | force le cookie « Secure » | automatique derrière HTTPS |
| `SEED_DEMO=1` | crée quand même les données de démo (déconseillé en ligne) | — |

## Mot de passe oublié (sur le serveur)
Dans le dossier de l'application : `node reset-password.js` (mode guidé) ou `node reset-password.js IDENTIFIANT MOT_DE_PASSE`.
Avec Docker : `docker compose exec app node reset-password.js IDENTIFIANT MOT_DE_PASSE`. Le mot de passe donné est temporaire : l'utilisateur devra en choisir un nouveau à la connexion.

## Plusieurs clients sur un serveur
Voir `multi/LISEZ-MOI.md`.
