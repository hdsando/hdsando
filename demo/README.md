# S.A.F.A. | Rapprochement du grand livre et de la balance

[English below](#english) · [Vue technique](../docs/SAFA.md) · [Résultats attendus](expected.csv)

**Question d’audit.** Les neuf comptes figurent-ils dans les deux sources et présentent-ils des soldes cohérents ? Les données sont fictives, en XAF entiers. Le seuil de 100 XAF sert uniquement à l’exercice.

Depuis la racine du dépôt, avec Python 3.9 ou une version ultérieure, sans installation de dépendances, exécuter les deux commandes suivantes. Sous Windows, remplacer si besoin `python3` par `py -3`.

```sh
python3 demo/reconcile.py
python3 demo/test_reconcile.py
```

| Contrôle | Résultat attendu | Interprétation |
|---|---:|---|
| Comptes distincts | 9 | 7 dans chaque fichier, dont 5 communs |
| Écarts hors seuil sur les comptes communs | 2 | 003 et 007 |
| Comptes présents d’un seul côté | 4 | 005 et 006 au grand livre, 008 et 009 à la balance |
| Somme des écarts | −11 289 XAF | 288 112 au grand livre moins 299 401 à la balance |

Le compte 002 présente exactement 100 XAF d’écart et respecte la tolérance. Le compte 003 dépasse le seuil d’un franc. Pour 006 et 009, le solde nul masque une absence si on ne lit que le statut. Vérifier aussi la colonne source. Un solde nul ne prouve pas l’absence d’écritures pendant la période.

## Vérification manuelle dans Excel

Utiliser uniquement une copie de test du classeur S.A.F.A. déjà assemblé, sans données réelles. La routine recrée la sortie RECONCIL. Les modules exportés seuls ne constituent pas un classeur exécutable.

1. Garder les en-têtes en ligne 1. Dans GLPROOF_DATA, charger [gl.csv](gl.csv) à partir de la ligne 2, compte en A au format texte, solde en D. Mettre les compteurs F à H à zéro.
2. Dans BALANCE_DATA, charger [balance.csv](balance.csv) de même en A et C. Conserver les zéros initiaux. Ne laisser aucune ligne résiduelle.
3. Dans PARAM, fixer B2 à 100 et laisser les exclusions D2:D50 vides. Lancer `ConstruireRapprochement` dans l’environnement de test.
4. Comparer les colonnes A, C, D, E, F et J de RECONCIL à [expected.csv](expected.csv) par numéro de compte, indépendamment de l’ordre. Pour 003, J doit indiquer « Match » malgré l’écart de −101. Vérifier aussi les quatre lignes orphelines.
5. Consigner la version d’Excel, le commit, le nombre de différences et un exemple synthétique dans le [rapport de test](../.github/ISSUE_TEMPLATE/reconciliation.md).

Le script Python refuse les doublons après normalisation, les comptes vides et les montants non entiers. Les fichiers fournis ont une seule ligne par compte. Le VBA peut traiter les doublons différemment. Les tests ne couvrent ni les exclusions, ni le score de risque, ni les macros Excel.

## English

Run the two commands above from the repository root. The first prints a reconciliation of synthetic integer XAF balances. The second checks the output against a hand-written fixture and exercises boundary and input cases. No dependencies or network access are required.

A match means the key occurs in both sources. It does not imply equal amounts. Expect five matched keys, four one-sided keys and a net difference of −11,289 XAF. This independent reference is intended for comparison with Excel. It does not execute VBA or verify the complete workbook.
