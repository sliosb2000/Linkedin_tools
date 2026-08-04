# Guide — Automatiser Acumatica avec Claude Code

Copie-colle les messages ci-dessous à Claude Code, dans l'ordre.

## 1. Installer le MCP Playwright

> Installe le serveur MCP Playwright pour Claude Code et vérifie qu'il fonctionne :
>
> ```
> claude mcp add playwright -- npx -y @playwright/mcp@latest
> ```
>
> Ensuite installe le navigateur :
>
> ```
> npx @playwright/mcp install-browser chrome-for-testing
> ```
>
> Redémarre Claude Code, puis confirme que les outils `mcp__playwright__*` sont disponibles.

## 2. Créer le fichier `.env` avec mes identifiants Acumatica

> Crée un fichier `.env` à la racine du projet avec ces variables:
>
> ```
> acu_login_ca = MON_IDENTIFIANT
> acu_pswd_ca  = MON_MOT_DE_PASSE
> ```
>

Puis **ouvre `.env` et remplace** `MON_IDENTIFIANT` / `MON_MOT_DE_PASSE` par tes vrais identifiants.

## 3. Tester la connexion

> Avec Playwright, connecte-toi à
> `https://pharmeng.acumatica.com/Frames/Login.aspx?CompanyID=PharmEng%20Technology%20Canada`
> en utilisant `acu_login_ca` et `acu_pswd_ca` du `.env`, et dis-moi ce que tu vois.

## 4. Créer des skills pour les tâches répétitives

> J'ai des tâches Acumatica que je refais souvent. Pour chacune, je vais te la décrire une fois,
> tu l'exécutes avec moi, puis tu en fais un **skill** réutilisable (via `/skill-creator`)
> pour que je puisse la relancer d'une seule commande.
>
> Commence par me demander : **« Quelle tâche veux-tu automatiser en premier ? »**
> et pose-moi les questions nécessaires (dates, projets, heures, etc.) avant de créer le skill.

---

**Rappels**
- Le `.env` ne doit jamais être partagé ni committé.
- Vérifie toujours avec une capture d'écran avant de sauvegarder, et **ne soumets jamais** sans confirmation.
