# PlotPicker 1.0.0 · Manuel

> En version 1.0.0, déposez une image et lancez la reconnaissance. Comparez les séries avec l’original, corrigez si nécessaire puis exportez les données. La reconnaissance et l’export sont désormais séparés. Les lots sont exportés automatiquement. F1 ouvre l’aide.

[简体中文](guide-zh-CN.md) · [繁體中文](guide-zh-TW.md) · [English](guide-en.md) · [日本語](guide-ja.md) · [한국어](guide-ko.md) · [Deutsch](guide-de.md) · **Français** · [Español](guide-es.md) · [Português (Brasil)](guide-pt-BR.md) · [Русский](guide-ru.md)

[PlotPicker](../README.md) · [Télécharger · Windows x64](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [SHA-256](../README.md#install)

Extrayez les données des graphiques d’images ou de PDF et comparez les courbes à l’original dans Excel.

**[05a · Relever un premier point](#first)** · [Export automatique](#guide) · [Excel, TXT, DAT](#export)

Enregistrez votre travail et fermez PlotPicker. Lancez le fichier EXE directement ou décompressez d’abord toute l’archive ZIP. Le programme d’installation propose la langue d’affichage de Windows. F1 ouvre l’aide dans la langue de l’interface.

[Choisir une méthode de lecture](#intro) · [Changer de langue et consulter l’aide rapide](#language) · [Reconnaître une image et créer un classeur](#guide) · [Redresser une photo ou un lot de pages](#photos) · [Régler la tolérance de détection](#recognition-precision) · [Retrouver les symboles masqués entre plusieurs panneaux](#overlap) · [Lire les graphiques et reconstruire une carte de chaleur](#graphs) · [Contrôler les barres et les graphiques mixtes](#bars) · [Vérifier les relevés et récupérer le travail](#review) · [Extraire des figures de PDF, Word, WPS et images](#document-batch) · [Enregistrer, reprendre et partager des projets](#library) · [Configurer un modèle et contrôler les échanges](#assistant) · [Connecter WorkBuddy, Codex ou PowerShell](#automation) · [Examiner tous les panneaux et les axes doubles](#whole) · [Interpréter les dates, les contraintes et les symboles](#readings) · [Mesurer un premier point sur 05a](#first) · [Suivre une branche et préserver les lacunes](#journey) · [Examiner les suggestions d’un modèle visuel](#vision) · [Saisir un tracé et sélectionner des pages PDF](#literature) · [Importer une image et changer de projet](#files)

[Vérifier ou régler l’étalonnage](#axes) · [S’exercer sur cinq types d’échelles](#scales) · [Délimiter les axes intérieurs et les encarts](#special)

[Associer la légende aux séries et aux cas](#legend) · [Pointer, insérer, réordonner et effacer](#pick) · [Reconnaître C14 et valider un brouillon](#auto) · [Corriger un croisement ou retracer une portion](#repair) · [Rééchantillonner une courbe de prévision](#sample) · [Comparer essai et prévision à X ou Y constant](#compare) · [Relier deux panneaux et les vérifier ensemble](#multi) · [Associer deux projets à q égal](#pair) · [Séparer les courbes CU et adapter l’échantillonnage](#cu-density) · [Consigner les décisions et traiter les retours absents](#cu-active) · [Comparer les parcours et recalculer les extrêmes](#cu-feedback)

[Exporter en Excel, TXT ou DAT](#export) · [Reproduire un traitement dans PowerShell](#batch) · [Retrouver les raccourcis et activer la licence](#keys) · [Installer et mettre à jour sous Windows x64](#updates) · [Résoudre les problèmes avant de partager](#faq)

<a name="intro"></a>

## Choisir une méthode de lecture

PlotPicker convertit un graphique en tableau de coordonnées. Une **série** désigne un ensemble de symboles ou une courbe. Le **cas** regroupe les séries d’un même essai. Par exemple, donnez des noms distincts aux cercles rouges et à la courbe de prévision rouge, puis affectez le cas VC aux deux séries. L’étalonnage associe les pixels aux valeurs des axes.

Pour obtenir rapidement un tableau, utilisez **Export auto**. Pour relever quelques valeurs, suivez l’exercice 05a. Pour plusieurs courbes, vérifiez les axes et la légende, puis corrigez le brouillon avant de l’exporter. Conservez le projet modifiable. La résolution et l’épaisseur du trait limitent la précision. Signalez tout croisement ambigu.

<a name="language"></a>

## Changer de langue et consulter l’aide rapide

**设置 → 语言 / Language → Français**

Paramètres → Langue → Français · Aide → Aide rapide

Le programme d’installation propose la langue d’affichage de Windows. F1 ouvre l’aide dans la langue de l’interface.

<a name="guide"></a>

## Reconnaître une image et créer un classeur

Appuyez sur **Ctrl+I** pour importer un fichier PNG, JPEG, BMP, TIFF, WebP ou GIF. La limite d’**Export auto** est de 160 Mio et 40 millions de pixels. Le bouton vert analyse toute l’image en mémoire sans clé de modèle. Il préserve le zoom et les points modifiés. Sans image ou avec l’exemple initial intact, il ouvre un sélecteur. Le message bleu en bas à gauche explique pourquoi une commande est indisponible.

Consultez le résumé **识图摘要**, puis **读数 1**. Les deux premières lignes indiquent les groupes, champs et unités. Les valeurs commencent ligne 3. Pour C14, recherchez quatre cas et huit séries. Le classeur est placé près du fichier ou dans `Documents\PlotPicker` pour les images collées et les exemples chargés. Pour exporter vos corrections, validez le brouillon puis utilisez **Ctrl+E**.

<a name="photos"></a>

## Redresser une photo ou un lot de pages

Photographiez une page à la fois sur un fond contrasté, avec les quatre coins et les bords visibles. Évitez les reflets et les ombres. Avec **Ctrl+I** ou **Ctrl+V**, PlotPicker corrige la perspective ou la courbure si les contours sont suffisamment nets. Vérifiez les coins et l’espacement des graduations avant d’étalonner. Les coordonnées u et v se rapportent à l’image redressée. Si le cadre est tronqué, réimportez l’original avec **Ctrl+Alt+I**.

Pour traiter un lot, sélectionnez plusieurs photos avec Ctrl ou Maj dans la boîte d’importation. Choisissez le dossier de destination puis vérifiez les copies PNG numérotées et le rapport CSV. Ce traitement conserve les originaux et l’image active. Il ne relève aucune valeur.

<a name="recognition-precision"></a>

## Régler la tolérance de détection

Dans **Paramètres → Tolérance de détection**, choisissez **Automatique** pour commencer. Le logiciel compare plusieurs rayons de recherche, généralement 3, 4 et 5 pixels, parfois de 2 à 7 selon la netteté. Les réglages peuvent varier selon le cas ou la courbe. À égalité, le logiciel privilégie 3 pixels.

Essayez **3 pixels** pour séparer des séries proches sur une image nette et **5 pixels** si des symboles décalés ou partiellement masqués manquent. Relancez **Export auto**, consultez le résumé et comparez les mêmes changements de direction. Le réglage reste enregistré sur ce poste. Il définit une plage de recherche sans garantir une erreur maximale ni modifier le nombre de décimales dans Excel. Les relevés existants restent inchangés.

<a name="overlap"></a>

## Retrouver les symboles masqués entre plusieurs panneaux

Importez en une seule image les graphiques issus du même essai, avec les axes et la légende complets. Lancez **Export auto**. PlotPicker compare les symboles, les couleurs et les grandeurs communes. Sur un diagramme de contraintes, un q bien visible sur le premier panneau peut aider à situer un symbole partiellement masqué sur le troisième. En cas de retournement, conservez l’ordre du parcours.

Dans **Paramètres → Colonnes Excel**, activez **Méthode de saisie** et **Notes de révision**. Lisez les commentaires des cellules jaunes. Distinguez un bord visible, une valeur calculée à partir d’un autre panneau et une estimation par interpolation. Vérifiez les écarts d’effectif dans le tableau d’essai d’origine. Les séries peuvent avoir des fréquences d’échantillonnage différentes.

<a name="graphs"></a>

## Lire les graphiques et reconstruire une carte de chaleur

Comparez les feuilles **重绘图表** et **导入原图**. Vérifiez les unités et les axes secondaires. Pour les barres d’erreur, soustrayez la valeur centrale de la borne supérieure et la borne inférieure de la valeur centrale. Une graduation de 20 % peut être stockée sous la forme 0,2 avec un format de pourcentage. Pour un diagramme ternaire, vérifiez que la somme approche 100. En coordonnées polaires, contrôlez l’origine et le sens des angles.

Dans **Paramètres → Graphiques spéciaux Excel**, choisissez **Image HD** et exportez une carte avec son échelle colorée. Vérifiez X ligne 2, Y colonne A et la première valeur en B3. Pour voir les couleurs évoluer, réexportez avec **Pixels par cellule**, modifiez B3 puis annulez.

Pour reconstruire le tracé, copiez la plage complète de la colonne A de **Python 复原 1** dans `plot.py` en UTF-8. Le script contient les données exportées et crée un PNG horodaté. Les modifications ultérieures du classeur restent indépendantes.

~~~powershell
python -m pip install -U numpy matplotlib
python plot.py
~~~

<a name="bars"></a>

## Contrôler les barres et les graphiques mixtes

Pour des barres horizontales ou verticales avec une origine commune et des graduations lisibles, lancez **Export auto**. Comparez les catégories par ligne et les séries par colonne. Dans **Paramètres → Colonnes Excel**, activez **Méthode de saisie** avant l’export pour distinguer la mesure au bout de la barre d’une annotation imprimée.

Par exemple, pour 50, 300, 1 000 et 3 000 itérations, les durées indiquées peuvent être de 7, 36, 123 et 332 minutes. Contrôlez surtout la barre courte, sensible à l’épaisseur du contour. Laissez vide une valeur illisible. Pour un graphique mixte, ouvrez **重绘数据 1** et vérifiez si la courbe en pourcentage se lit sur l’axe droit.

<a name="review"></a>

## Vérifier les relevés et récupérer le travail

Dans **Fichier → Vérification et récupération**, enregistrez le dernier résultat avec l’image par **Ctrl+Alt+S**, puis rouvrez-le avec **Ctrl+Alt+R**. Un nouvel **Export auto** relancerait l’analyse. Dans **Relevés**, cliquez sur une cellule pour voir sa source et, si possible, sa position sur l’image. Avec **F4**, parcourez les alertes. **Ctrl+Page suivante** et **Ctrl+Page précédente** changent de page.

**Ctrl+Alt+E** extrait uniquement les observations directes, traçables, intactes et sans alerte. Gardez le classeur complet pour les estimations et corrections.

En cas de modification, PlotPicker vérifie environ toutes les 30 secondes si une copie locale est nécessaire. Après une interruption, ouvrez-la avec **Ctrl+Alt+O**, vérifiez l’heure et enregistrez sous un autre nom. Les dernières saisies en attente peuvent manquer.

<a name="document-batch"></a>

## Extraire des figures de PDF, Word, WPS et images

Dans **Assistant → Par lot**, sélectionnez plusieurs documents ou images avec Ctrl et choisissez un dossier accessible en écriture. L’opération est locale et ne demande aucune clé. Si une base est connectée, répondez Oui pour y ajouter les projets réussis ou Non pour créer seulement des fichiers. **Arrêter** conserve les résultats déjà produits.

Pour tester, insérez C14 dans un DOCX et ajoutez une légende sous la figure. Vérifiez le titre, la source et la page dans le rapport JSON. Ouvrez le classeur de chaque figure et, si disponible, le brouillon `.plotdraft` avec **Ctrl+O**. Les anciens formats DOC ou WPS peuvent nécessiter une conversion locale. Si une figure manque, essayez une copie DOCX ou PDF, ou importez un cadrage haute résolution avec la légende et les axes.

<a name="library"></a>

## Enregistrer, reprendre et partager des projets

Dans **Fichier → Projets**, recherchez `01-001` et appuyez sur Entrée. Double-cliquez sur le résultat pour l’ouvrir. La première connexion crée une copie personnelle de la base d’exemples. Une mise à jour conserve cette copie. Utilisez **Ctrl+Maj+S** pour travailler sur un fichier distinct. **Ctrl+S** enregistre le projet validé au format `.plotpicker`. **Réviser → Brouillon** conserve un travail en cours au format `.plotdraft`.

Pour regrouper des projets, choisissez **Créer base**, nommez le fichier `.plotlibrary`, ajoutez une note et cliquez sur **Stocker**. Sélectionnez une entrée puis **Actualiser** pour la remplacer. Enregistrer séparément ne modifie pas la base. Faites-en une copie avant de la déplacer et déconnectez-la d’abord. Le fichier SQLite contient des images et des relevés en clair.

Les projets supprimés sont placés dans la **Corbeille** de la bibliothèque. Sélectionnez le projet et cliquez sur **Restaurer une copie** pour le récupérer sous un nouvel identifiant.

<a name="assistant"></a>

## Configurer un modèle et contrôler les échanges

Ouvrez **Assistant → Modèle**. Vérifiez le fournisseur, l’adresse du service et l’identifiant du modèle. Saisissez votre clé, puis enregistrez. Les paramètres sont chiffrés pour le compte Windows actif avec DPAPI. L’enregistrement ne contacte pas le service. Pour DeepSeek, la fenêtre par défaut comprend 1 048 576 jetons, réponse comprise. Saisissez par exemple 32768 si le modèle l’exige. **Max** rétablit la valeur par défaut.

Demandez le nombre de points avec **Ctrl+Entrée**. Vérifiez les opérations proposées avant de cliquer sur **Valider**. L’arrêt interrompt les étapes suivantes sans annuler les précédentes. **Nouveau** ouvre une discussion vide et conserve l’historique enregistré. Le service choisi peut recevoir des messages récents, l’état de l’espace de travail et les résultats. Pour des données sensibles, privilégiez un service local de confiance. Gardez vos clés hors des messages.

<a name="automation"></a>

## Connecter WorkBuddy, Codex ou PowerShell

Sous le même compte Windows, ouvrez **Assistant → MCP / CLI**, vérifiez le service local et relevez le PID du processus. Pour WorkBuddy, copiez la configuration JSON et ajoutez l’entrée `plotpicker` dans `mcpServers`. Pour Codex, intégrez la configuration copiée à `config.toml`. Régénérez-la après tout déplacement de l’application.

Demandez d’abord au client d’appeler `plotpicker_sessions` et `plotpicker_state` en lecture seule. Vérifiez le PID, l’onglet et le nombre de points. Dans PowerShell, depuis le dossier d’installation, utilisez ces commandes.

~~~powershell
.\plotpicker.cmd ui sessions
.\plotpicker.cmd ui state
.\plotpicker.cmd ui describe
.\plotpicker.cmd ui audit
.\plotpicker.cmd mcp-config
~~~

Le client n’a pas besoin de votre clé de modèle. Il peut accéder au travail non enregistré et transmettre des résultats à son service. Pour désactiver le contrôle externe, définissez `PLOTPICKER_AUTOMATION=0` avant de lancer PlotPicker.

<a name="whole"></a>

## Examiner tous les panneaux et les axes doubles

Importez ou collez l’image complète puis appuyez sur **Ctrl+Maj+A**. PlotPicker recherche les cadres, les axes, les symboles et les entrées de légende. Dans **En attente**, parcourez les pages. Pour chaque axe Y, vérifiez le côté, l’unité et le sens des graduations. Trois panneaux peuvent donner cinq pages de lecture si deux panneaux possèdent un axe droit. Par exemple, le déplacement d’un joint en mm se lit à gauche et la température quotidienne en °C à droite.

Avant validation, **Ctrl+S** conserve le groupe en brouillon. Examinez les pages vides et corrigez les erreurs visibles. Validez toutes les pages puis enregistrez le projet.

<a name="readings"></a>

## Interpréter les dates, les contraintes et les symboles

Après le contrôle de l’image entière, ouvrez **Analyse spéciale** avec **Ctrl+Maj+J**. Pour un axe temporel, choisissez les observations individuelles, le regroupement par jour arrondi ou les sommets de la courbe. Le regroupement retient une observation représentative par série et par jour. Comparez les extrêmes avant de l’adopter. Une date laissée vide indique une incertitude. Pour un relevé à la seconde sur plusieurs années, consultez la table source.

Si une échelle radiale manque, vérifiez les unités et le cas sur le panneau associé, ou indiquez un rayon connu et non nul. Sinon, gardez les pixels. Pour un symbole masqué, distinguez un contour partiel d’une estimation par les points voisins et conservez l’intervalle de référence.

<a name="first"></a>

## Mesurer un premier point sur 05a

Enregistrez votre travail puis ouvrez **Aide → Exemples → 05a**. Avec **Cadre**, délimitez le panneau supérieur gauche du haut de l’axe gauche à l’extrémité droite de l’axe inférieur, sans les chiffres. Dans **Axes**, gardez les pixels et choisissez deux échelles linéaires. X représente εₐ de 0 à 12 % vers la droite, Y représente q de 0 à 150 kPa vers le haut.

Cliquez sur **Manuel**. Au centre, vérifiez que X vaut environ 6 et Y environ 75. Choisissez la série d’essai VC. Zoomez et cliquez au centre du cercle rouge vide juste après X = 6. Attendez-vous à **6,2 % et 135 kPa**. Vers 132 kPa, vous avez probablement visé la courbe continue. Annulez avec Ctrl+Z et recommencez.

Enregistrez avec **Ctrl+S**, exportez avec **Ctrl+E** puis vérifiez A3 et B3 dans **读数 1** avec les colonnes par défaut.

<a name="journey"></a>

## Suivre une branche et préserver les lacunes

Appuyez sur **Ctrl+Maj+R**, sélectionnez une ligne puis cliquez sur **Ensemble**. Examinez la trajectoire avant et après chaque embranchement. Repérez aussi le départ et l’extrémité. Pour choisir une branche, cliquez à l’endroit où le trait se détache nettement. Vérifiez l’aperçu orange sur toute la portion concernée avant de cliquer sur **Appliquer**.

Lorsque deux courbes se confondent, conservez le segment partagé si le trajet est identifiable. Si la sortie reste incertaine, laissez une rupture. **Ctrl+Maj+U** permet de revoir rapidement les branches de déchargement et les départs masqués par un axe. Contrôlez l’ordre des points dans **Données**.

<a name="vision"></a>

## Examiner les suggestions d’un modèle visuel

Une fois les axes étalonnés, appuyez sur **Ctrl+Maj+I**. Choisissez la zone à analyser et prévisualisez les fragments d’image avant de décider lesquels communiquer. Pour une analyse locale, démarrez d’abord un service visuel compatible sur votre poste. Vous pouvez aussi poursuivre la saisie manuelle sans modèle.

Comparez chaque proposition à l’image. Contrôlez les unités, les légendes, les pointes de flèches et les rôles respectifs des symboles et des lignes. Acceptez, rejetez ou reportez chaque décision. Si une branche manque de repères, gardez-la en attente. Après transfert dans **Légende**, vérifiez de nouveau les séries et les cas avant de valider.

<a name="literature"></a>

## Saisir un tracé et sélectionner des pages PDF

Sur une image ouverte, lancez **Saisie rapide** avec **Ctrl+Q**. Pour coller et démarrer directement, utilisez **Ctrl+Maj+V**. Cliquez sur le trait voulu. Vérifiez les limites des segments avant de réutiliser les coordonnées interpolées. Conservez la distinction entre symboles mesurés, points échantillonnés sur une tendance et interpolation.

Pour un document de plusieurs pages, ouvrez **Lot de PDF** avec **Ctrl+B**. Sélectionnez le fichier et le dossier des brouillons, indiquez les pages puis vérifiez les cadres cochés. Associez une table source seulement si les séries et les unités concordent. En cas de problème, relancez l’élément concerné. Pour une seule page vectorielle, utilisez **Ctrl+Alt+I**.

<a name="files"></a>

## Importer une image et changer de projet

Utilisez **Ctrl+I** pour un fichier et **Ctrl+V** pour le presse-papiers. Si le curseur se trouve dans une zone de texte, cliquez d’abord sur le graphique. Incluez les titres, les graduations et la légende. Les zones transparentes apparaissent en blanc. Seule la première image d’une animation est lue. HEIC et HEIF dépendent des codecs Windows. Pour examiner les tracés vectoriels d’un PDF d’une page, d’un SVG ou d’un WMF, utilisez **Ctrl+Alt+I**.

**Ctrl+O** rouvre le projet avec son image et son étalonnage, même si l’original a été déplacé. **Ctrl+W** ferme le projet, **Alt+F4** quitte le programme. Lors d’une demande d’enregistrement, **Annuler** conserve le projet ouvert. Vérifiez séparément les saisies en attente et le brouillon.

<a name="axes"></a>

## Vérifier ou régler l’étalonnage

Cliquez sur **Lire les axes**, puis sur **Choisir panneau**. Inspectez les quatre bords, les unités, les signes moins, les décimales et les types d’échelles. Dans **Vérifier l’échelle**, un cadre bleu désigne la graduation active. Un point d’exclamation signale une graduation exclue, un astérisque une correction. Un écart important en pixels indique que les autres graduations prédisent une position différente.

Saisissez la bonne valeur et appuyez sur Entrée ou **Recalculer**. Effacez tout titre pris pour une graduation. Pour un réglage manuel, cadrez le tracé et choisissez deux graduations connues et éloignées par axe. Testez une intersection indépendante. Pour passer de MPa à kPa, multipliez aussi les valeurs des deux repères par 1 000.

<a name="scales"></a>

## S’exercer sur cinq types d’échelles

Choisissez un exemple, enregistrez le PNG puis importez-le dans PlotPicker. Désactivez l’aimantation et cadrez le rectangle. Saisissez les valeurs imprimées, même sur un axe logarithmique. Sur cet axe, toutes les valeurs doivent être strictement positives. Vérifiez le cercle central en lisant X de gauche à droite et Y de bas en haut.

En linéaire, X de 0 à 20 et Y de 0 à 100 donnent (10, 50). Avec X logarithmique de 1 à 10 000, le centre devient (100, 50). Avec Y logarithmique de 0,01 à 100, attendez (10, 1) si X est linéaire et (100, 1) si les deux axes sont logarithmiques.

Avec X de 20 à 0 et Y de 60 à −20, le centre vaut (10, 20). Si seuls les bords concordent, vérifiez les types d’échelles.

<a name="special"></a>

## Délimiter les axes intérieurs et les encarts

Utilisez **Entier** pour retrouver le cadre et **Panneau** pour examiner chaque tracé. Lorsque les axes se croisent à l’intérieur, délimitez le rectangle extérieur des données puis sélectionnez des graduations clairement chiffrées. Si la valeur d’une extrémité manque, prenez une référence intérieure connue. Respectez les signes des profondeurs et vérifiez le sens de lecture d’un axe horizontal supérieur.

Un encart ou une rupture d’axe peut nécessiter un étalonnage distinct. Contrôlez les points répétés entre l’encart et le graphique principal. Pour une figure composite, enregistrez l’ensemble des panneaux avant de préparer un brouillon portant sur un seul tracé.

<a name="legend"></a>

## Associer la légende aux séries et aux cas

Dans **Axes**, choisissez **Valider et voir la légende**. Sélectionnez une ligne et retrouvez le symbole ou la pointe de flèche correspondante sur l’image. Vérifiez la couleur, le style, le rôle et le cas. Cliquez sur **Modifier** après chaque correction. Écartez les faux éléments avec **Exclure** en conservant au moins une entrée.

Nommez par exemple les deux séries « VC essai » et « VC prévision ». Affectez-leur le même cas VC et les rôles **Essai** et **Prévision**. Cliquez sur **Valider les paires et séries**. Si des points existent déjà, utilisez **Gérer séries** pour les modifications individuelles. Pour un exemple déjà configuré, choisissez **Garder séries**.

<a name="pick"></a>

## Pointer, insérer, réordonner et effacer

Affichez la superposition et déverrouillez la série active. Dans **Données**, zoomez à la molette et déplacez la vue avec le bouton droit ou central. **P** active le pointage, **I** insère entre deux voisins. Avec Tab, figez la loupe, double-cliquez dedans puis appuyez de nouveau sur Tab. Déplacez un point sélectionné avec les flèches à raison de 1 pixel ou de 0,1 avec Maj. **Appliquer XY** valide une saisie numérique.

Avec **R**, parcourez les points dans l’ordre souhaité. Avec **E**, vérifiez les points rouges à effacer. Maj et un glissement vertical règlent le rayon. Échap annule avant relâchement, Ctrl+Z après. **V** alterne entre l’image seule et les courbes.

Sélectionnez le premier point d’un nouveau segment puis **Diviser**. **Fusionner** rétablit la liaison. Après validation, Ctrl+C copie les coordonnées d’origine avec les ruptures, Ctrl+Maj+C ajoute les détails et Ctrl+Alt+C inclut toutes les séries du panneau.

<a name="auto"></a>

## Reconnaître C14 et valider un brouillon

Chargez C14 puis cliquez sur **Lire les axes**. Vérifiez que X va de 0 à 20 % et Y de 0 à 14 000 kPa. Choisissez **Garder séries**. Dans **Auto**, vérifiez les huit styles des quatre cas. Sélectionnez la série active ou toutes les séries visibles déverrouillées. Un lot ordinaire accepte jusqu’à douze séries.

Si le logiciel confond un échantillon de la légende avec un point, délimitez-le précisément avec **Exclure zone**. Lancez la détection. Dans le brouillon, utilisez **Problème suiv.** pour examiner les alertes orange. Corrigez le tracé et contrôlez aussi les extrémités et les sommets sans alerte. Lisez tout avertissement de remplacement avant de cliquer sur **Valider**.

<a name="repair"></a>

## Corriger un croisement ou retracer une portion

Dans **Réviser**, parcourez les groupes, puis examinez les points concernés. **Vérifié** conserve le motif d’origine et enregistre votre contrôle sans déplacer le point. Corrigez une erreur isolée en faisant glisser le point dans **Données**.

Pour reprendre une portion entière, choisissez une courbe visible et déverrouillée puis **Retracer**. Indiquez deux sommets d’origine corrects du même segment continu. Entre le premier et le dernier clic, utilisez Maj+clic pour ajouter jusqu’à 32 points de guidage. Si deux courbes échangent leurs fins de parcours, choisissez une autre courbe modifiable de même rôle. Cliquez sur **Permuter** au croisement réel, puis contrôlez les deux portions surlignées avant d’appliquer.

<a name="sample"></a>

## Rééchantillonner une courbe de prévision

Après validation, ouvrez **Échant.** et sélectionnez une prévision visible et déverrouillée avec au moins deux sommets. Fixez le nombre de points ou l’intervalle. Pour X croissant de 0 à 20 sur un seul segment, 101 points donnent un pas de 0,2. Sur un axe en pourcentage, ce sont 0,2 point de pourcentage. Préférez Y pour une courbe quasi verticale et la longueur d’arc en pixels pour une boucle.

Cliquez sur **Aperçu**. Si l’écart dépasse un pixel, augmentez le nombre de points. Cette mesure évalue la fidélité au tracé. Les extrémités sont préservées, sans interpolation entre segments. Utilisez **Appliquer** ou **Restaurer points**. Les observations expérimentales restent intactes.

<a name="compare"></a>

## Comparer essai et prévision à X ou Y constant

Affectez le même cas aux deux séries. Dans **Comparer**, fixez X pour comparer Y, ou Y pour comparer X. Localisez une observation et examinez l’intersection de la courbe prévue. L’écart se calcule toujours par **prévision moins observation**. Les calculs reposent sur les sommets d’origine, quelle que soit la densité d’échantillonnage choisie pour l’export.

Pour une boucle, examinez les candidats violets dans l’ordre du tracé. Utilisez **Choisir branche** pour la ligne et le sens en cours. **Effacer** rétablit la sélection automatique. Laissez les valeurs hors plage et les intersections indécises vides. Répétez le contrôle après toute modification des points ou des axes.

<a name="multi"></a>

## Relier deux panneaux et les vérifier ensemble

Dans **Panneau**, créez les panneaux à partir de leurs cadres ou fusionnez des projets individuels. Essayez 05a et 05b avec X commun. Dans **Relier**, associez les cas, confirmez les unités et désignez A et B. Sélectionnez un sommet sur A puis inspectez son correspondant sur B. Vérifiez les ruptures et les intersections proches des changements de direction.

Enregistrez le groupe. **Ctrl+Maj+E** exporte la paire sélectionnée. Dans **三列配读**, copiez par exemple εₐ, q et p′. La feuille **双图配读** indique les critères de rapprochement. Faites correspondre la variable commune et la branche, même si les numéros de ligne diffèrent. Laissez les données absentes vides. Répétez l’association après correction.

<a name="pair"></a>

## Associer deux projets à q égal

Cette procédure nécessite deux projets validés, des axes linéaires et des pixels source identiques. Les noms de fichiers peuvent différer. Exprimez q en MPa. L’exercice ordinaire 05a utilise des kPa.

À partir de l’image entière, préparez B avec p′ en MPa ou e sans unité en abscisse et q en ordonnée. Validez les trajectoires d’essai, dont une avec au moins deux sommets. Enregistrez `B.plotpicker`. Réimportez la même image pour A avec εₐ en % et q en MPa. Vérifiez les pressions ou indices des vides initiaux, validez et enregistrez A.

Depuis A, appuyez sur **Ctrl+Maj+E**, sélectionnez B en lecture seule et créez un classeur. Dans **按 q 配读**, comparez les sommets voisins de B. Respectez l’ordre de chargement, déchargement et rechargement. Trier par q mélangerait les branches.

<a name="cu-density"></a>

## Séparer les courbes CU et adapter l’échantillonnage

Pour les essais CU sur sable de Toyoura, préparez les panneaux A et B comme pour la lecture à q égal. Vérifiez les pointes de flèches et suivez séparément la montée, la descente et la reprise de charge des courbes de même couleur. Contrôlez en priorité les lignes signalées et comparez le résultat à q égal à l’estimation contrainte par un sommet ou un creux.

La feuille **CU自适应取样** retient par défaut jusqu’à 49 sommets appariables par cas. Retrouvez chaque numéro de sommet A dans le tableau complet. Pour modifier le nombre de points ou imposer un pas d’arc uniforme, essayez ces commandes dans le dossier des deux projets.

~~~powershell
.\plotpicker.cmd export ".\A.plotpicker" --with-b ".\B.plotpicker" --cu-points 80 -o ".\cu80.xlsx"
.\plotpicker.cmd export ".\A.plotpicker" --with-b ".\B.plotpicker" --cu-points 80 --cu-uniform -o ".\uniforme80.xlsx"
~~~

<a name="cu-active"></a>

## Consigner les décisions et traiter les retours absents

Après une analyse avec `scan`, ouvrez `主动复核.html` dans les résultats. Comparez les deux trajectoires complètes au-delà du croisement. Validez seulement les choix appuyés par l’image. Exportez les réponses et fournissez-les avec `--cu-answers` pour cette image. Utilisez `--cu-library` pour conserver les décisions confirmées. Ne mélangez pas ces réponses avec `--cu-feedback`, `--cu-local` ou `--picks`.

Conservez pour chaque passe l’image inchangée, les réponses et la base de décisions. Vérifiez toute suggestion transférée sur une nouvelle image. Si le trajet de retour manque, comparez séparément les hypothèses de reconstruction et la référence à pression constante. Laissez p′ vide dans le tableau principal si le choix reste incertain.

<a name="cu-feedback"></a>

## Comparer les parcours et recalculer les extrêmes

Ouvrez `候选复核.html` dans le dossier d’analyse de l’image. Utilisez les flèches pour parcourir les candidats et comparez les deux branches de chaque retournement. Pour rejouer une sélection globale exportée depuis cette page, utilisez `--cu-feedback`. Pour préciser le trajet, ouvrez `折返复核.html` et transmettez le choix avec `--cu-route`. La page `峰谷复核.html` permet de placer les repères des sommets et creux pour `--cu-pins`.

Relancez le calcul dans un nouveau dossier et comparez les superpositions, y compris les branches voisines. Une seule décision peut déplacer une portion entière. Par défaut, `--cu-library` fournit des suggestions. Réservez `--cu-transfer` au reclassement contrôlé entre images et vérifiez chaque transfert.

<a name="export"></a>

## Exporter en Excel, TXT ou DAT

Terminez l’étalonnage, appliquez ou fermez les aperçus, vérifiez qu’un point au moins existe puis validez et enregistrez. Les séries masquées ou verrouillées contenant des données sont incluses. Le rééchantillonnage appliqué détermine les valeurs des prévisions.

**Ctrl+E** crée un XLSX, même sans Excel installé. Dans **读数 1**, lisez les paires X et Y dès la ligne 3. Pour C14, A et B contiennent les observations du cas 800, C et D sa prévision, E sépare les cas. Modifiez les relevés en conservant les formules de **重绘数据**. Dans **Paramètres → Colonnes Excel**, ajoutez au besoin u vers la droite, v vers le bas, la méthode et les notes.

**Fichier → Exporter TXT** produit un texte UTF-8 avec BOM, en-têtes et tabulations. Importez les noms comme texte pour garder les zéros initiaux. **Exporter DAT** écrit en UTF-8 sans BOM. Ignorez les lignes commençant par #. Deux valeurs X et Y sont séparées par une tabulation et les segments par une ligne vide. 12 % s’écrit 12.

<a name="batch"></a>

## Reproduire un traitement dans PowerShell

Ouvrez PowerShell dans le dossier de `plotpicker.cmd`. Traitez l’image fournie dans un nouveau dossier.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Vérifiez le classeur XLSX, le brouillon modifiable et la liste JSON. À titre de comparaison, la version 0.3.0 relevait 1 629 points candidats répartis sur trois feuilles. La commande traite tous les panneaux.

La commande `whole` regroupe les pages en brouillon. `scan` produit `index.json` et des dossiers numérotés contenant `overlay.svg` et `draft.json`. Pour reprendre dans l’application, ouvrez le fichier `.plotdraft`. Pour exporter un projet enregistré sous le nom indiqué, utilisez les commandes suivantes.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

Les dossiers sont lus au premier niveau. Pour rejouer des sélections, gardez l’image intacte et limitez le fichier de points à 256 Kio.

<a name="keys"></a>

## Retrouver les raccourcis et activer la licence

Utilisez **Alt+F**, **Alt+E**, **Alt+V** et **Alt+H** pour ouvrir respectivement Fichier, Édition, Affichage et Aide. Ctrl+I importe une image, Ctrl+O ouvre un projet, Ctrl+S enregistre et Ctrl+E exporte. Ctrl+Z annule une modification, Ctrl+Y la rétablit et Échap ferme un aperçu. Ouvrez le manuel avec **F1**, puis recherchez avec Ctrl+F ou imprimez avec Ctrl+P.

La barre de titre indique les jours d’essai restants sur 30 ou l’état d’activation. Dans **Aide → Inscription et licence**, copiez l’ID machine, suivez les instructions, collez le code puis cliquez sur **Activer**. Gardez ces données privées. Après expiration, la consultation et l’enregistrement restent disponibles. Le pointage, les brouillons, les exports et le traitement en ligne de commande nécessitent une licence valide.

<a name="updates"></a>

## Installer et mettre à jour sous Windows x64

Dans la section Assets de la version GitHub voulue, téléchargez le fichier EXE ou extrayez entièrement le ZIP complet. Vérifiez le SHA-256 du fichier choisi avant de l’utiliser. Les archives automatiques de code source contiennent uniquement la documentation publique. Enregistrez vos projets et quittez l’ancienne version avant l’installation. Conservez le dossier d’origine lors d’une mise à jour.

Le programme installé recherche les mises à jour environ quatre secondes après le démarrage. Pour lancer la vérification manuellement, ouvrez **Aide → À propos de PlotPicker → Rechercher des mises à jour**. Vérifiez la version et la taille avant de télécharger. Après contrôle du manifeste signé et de l’empreinte du fichier, une seconde confirmation lance l’installation. Refusez pour poursuivre votre travail. Vérifiez la version après redémarrage.

<a name="faq"></a>

## Résoudre les problèmes avant de partager

**Un clic n’ajoute aucun point.** Dans **Données**, vérifiez l’étalonnage, affichez la superposition, déverrouillez la série et activez **Pointer**.

**L’export est grisé.** Attendez la fin de la détection. Appliquez les saisies, fermez les aperçus, vérifiez la présence de points et validez le brouillon.

**Le classeur ne s’ouvre pas.** Suivez le chemin indiqué et choisissez Excel ou WPS avec « Ouvrir avec ». Si le fichier de destination est déjà ouvert, fermez-le ou changez de nom.

**Les effectifs diffèrent.** Vérifiez le panneau, le côté de l’axe, l’échantillonnage et les ruptures. Comparez les extrémités et les extrêmes de chaque série à l’original. Vérifiez les informations visibles sur l’image jointe avant de partager et conservez le projet avec les résultats.
