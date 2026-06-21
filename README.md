# Word → SPIP

Petite application web qui convertit un document **Word (.docx)** au format **SPIP**,
en reproduisant fidèlement la macro VBA **« Word2spip v3 »** (Alexis Dupont-Roc /
Tony Gheeraert) contenue dans le modèle `Document Spip.dot`.

On dépose un `.docx`, l'app le transforme côté serveur et affiche le texte SPIP
prêt à **copier-coller** dans le CMS (bouton « Copier » + export `.txt`).

## Règles de conversion (extraites du VBA `versSpip`)

| Élément Word | Sortie SPIP |
|---|---|
| Titre 1 (Heading 1) | `{{{texte}}}` |
| Titre 2 (Heading 2) | `{{texte}}<br />` |
| Titre 3 (Heading 3) | `{texte}<br />` |
| Style « Citation » | `<blockquote>texte</blockquote>` |
| Style « Poesie » | `<poesie>texte</poesie>` |
| Italique | `{texte}` |
| Gras | `{{texte}}` |
| Gras + italique | `{{ {texte} }}` |
| Style/couleur « Code » (gris) | `<code>texte</code>` |
| Style/couleur « Html » (turquoise) | `<html>texte</html>` |
| Style « Liste » / puces (numPr) | `- texte` |
| Notes de bas de page / fin | `[[texte]]` (l'italique des notes → `{...}`) |
| Liens hypertexte internes (diploweb.com, ancres, relatifs) | `[ancre->url]` (raccourci SPIP, même onglet) |
| Liens hypertexte externes (autre domaine) | `<a href="url" class="spip_out" target="_blank" rel="noopener">texte</a>` (nouvel onglet) |
| Tableaux | `\|cellule \|cellule \|` + lignes vides avant/après ; `\|` littéral → `<html>\|</html>` |
| Images | `<IMGn\|left>` (placeholder, n = ordre d'apparition) |
| Style « Lien en code SPIP » | laissé tel quel (code SPIP déjà saisi) |

### Fidélité au comportement de la macro

- Ordre d'application **gras+italique → italique → gras** (les combinaisons d'abord).
- Les **guillemets ne sont pas convertis** (`spip_guil` est commenté dans la macro d'origine).
- Le gras hérité d'un **style de titre disparaît** (le paragraphe repasse en Normal avant `spip_gras`) :
  seul le **formatage direct** des runs est pris en compte.
- Les styles inconnus sont traités comme du texte Normal.

### Limites connues

- Les anciens fichiers **`.doc`** (binaires Word 97-2003) ne sont pas pris en charge
  directement : ouvrez le document dans Word et **enregistrez-le en `.docx`**.
- Les **images** ne sont pas transférées (impossible côté navigateur) : l'app insère
  le placeholder `<IMGn|left>` et rappelle de les téléverser dans SPIP.

## Développement

```bash
npm install
npm run dev      # http://localhost:3000
npm run build    # build de production
```

Stack : Next.js 16 (App Router) · TypeScript · Tailwind. Parsing OOXML via `jszip`
+ `@xmldom/xmldom`. La conversion se fait dans `src/lib/spip-converter.ts`
(testable indépendamment), exposée par l'API `POST /api/convert`.

## Déploiement (Vercel)

```bash
npx vercel        # préversion
npx vercel --prod # production
```

## Ressources

Le dossier `ressources/` contient les fichiers d'origine analysés :
`Document Spip.dot` (macros VBA) et des documents Word d'exemple.
