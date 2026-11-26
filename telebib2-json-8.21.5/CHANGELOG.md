# Changelog

Change log for the Telebib2 schema registry (JSON Schema).

## Versioning

Le registre porte sa propre version (champ `registryVersion` dans `compatibility.json`), **alignée sur la version de la base Telebib2** (`VERSION_TB2`) dont les schémas sont dérivés, suivie d'un numéro de correctif propre au JSON.

- **`<major>.<minor>`** — la version DB reflétée par le registre, reprise telle quelle. Elle change quand le mainteneur publie une nouvelle version de la base.
- **`.<patch>`** — les corrections apportées côté JSON entre deux versions DB : bugfix, alignement, nettoyage de forme. Repart à `0` à chaque nouvelle version DB.
- **`dbVersion`** répète la version DB seule, pour que le lien soit lisible sans découper `registryVersion`.

**Ce n'est pas du SemVer.** Un incrément de `minor` suit la cadence de la base et peut être cassant : les versions DB retirent régulièrement des valeurs de liste, ce qui invalide des payloads jusque-là valides. Se fier au numéro pour présumer la compatibilité serait une erreur — le CHANGELOG fait foi.

**Version et release sont deux axes distincts.** Une version DB peut porter des changements pour plusieurs releases à la fois — 8.10, 8.15 et 8.16 en portaient pour `202601` *et* `202701` — et le registre héberge simultanément 9 releases actives. L'axe release vit dans le nommage `<MIG>.<YYYYNN>.json`, dans les `validFrom`/`obsoleteFrom` de `compatibility.json` et dans le routage du `schemaRouter`. Jamais dans la version du dépôt, jamais dans des branches.

**Go-live (1er janvier 2027)** : `status` passe de `pre-release` à `published`. La numérotation ne change pas — il n'y a pas de bascule CalVer.

Version actuelle : **`8.21.5`** — DB `8.21` du 2026-09-07, `releaseTarget: 202701`, `status: pre-release`.

## [Published] — 2026-09-16 — Quittances : le qualifiant de période devient une propriété codée

`registryVersion` passe à **`8.21.5`** — correctif côté JSON, DB inchangée en `8.21`.

### Constat

Le segment PER de M0304 et M0308 porte le qualifiant X072, data element à valeurs prédéfinies (`Preval` 1 ; dix valeurs actives dans `A_DE_QUALIFIANT` : 001 à 008, 010 et 011). Le MCI de M0304 s'en sert comme d'une sémantique (« in PER+004/007/008, potentially in PER+001/002/003 » pour les fonds) et le MIG DonCompt fige PER+003. Mais la cellule du MIG vaut `x--x`, déclaration libre, dans M0304 depuis 201801 et dans M0308 depuis sa création, là où elle valait `xxx` jusqu'en 201701. Le JSON n'avait aucune propriété pour ce qualifiant, le pivot du site ne connaissait que `per+xxx` → `periodEntries`, et le convertisseur émettait un PER nu. Une quittance en prorata, en avance, en versement libre ou en retrait n'était pas exprimable.

### Corrigé

- Nouvelle liste **`periodQualifier_V1`** (X072, version 1) : dix valeurs dans l'ordre des codes, noms dérivés du `LblTech` à initiale minuscule — `lessProportion`, `plusProportion`, `insuredPeriod`, `voluntaryDeposit`, `advanceOnSettlement`, `advanceBalanced`, `withdrawal`, `fundArbitration`, `indemnificationPeriodAsAssessed`, `indemnificationPeriodAsCashedOut` —, libellés FR/NL de la base.
- **M0304, M0308** : propriété `periodQualifier` dans `PeriodEntry`, **requise** puisque X072 est obligatoire dans le segment. Cassant : une entrée de période sans qualifiant est désormais rejetée. Les quatre payloads du registre reçoivent `insuredPeriod`.
- Autorité de nommage : ligne `PER;X072;PeriodQualifier;periodQualifier` ajoutée dans `consolidated_json.csv` (dépôt workflow, ordre des data elements). Ligne `x072` équivalente insérée dans `c66e3_telebib_edi2json` de la base joomla (1093 lignes), `source_hash` de toutes les lignes réaligné sur le sha256 du nouveau fichier. Le convertisseur peut désormais émettre `PER+003` au lieu d'un PER nu.

Vérifié 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages `min` et `full`, rapports `validation/` régénérés au 2026-09-16 ; les quatre payloads M0304 et M0308 avec `insuredPeriod` acceptés ; entrée de période sans qualifiant rejetée, valeur inconnue rejetée, `voluntaryDeposit` et `indemnificationPeriodAsCashedOut` acceptés.

### À signaler au mainteneur de la base

- La cellule X072 du PER vaut `x--x` dans M0304 depuis 201801 et dans M0308 ; le joker attendu pour un qualifiant à liste est `xxx`, comme jusqu'en 201701.
- Le MCI de M0304 dit « 0..n présences » pour un PER que le MIG rend obligatoire depuis 201801.

## [Published] — 2026-09-16 — Composants garantie : discriminant obligatoire et fermeture

`registryVersion` passe à **`8.21.4`** — correctif côté JSON, DB inchangée en `8.21`.

### Constat

Vérifié sur les deux moteurs : dans `perRodIcdGen` et `perRodIsdGen` (quittances), `guaranteeType` n'était pas déclaré — absent, fantaisiste ou accompagné d'une propriété inconnue, tout passait ; les chaînes de dispatch le testaient sans jamais le typer. Dans `guarantee` et `subGuarantee` (contrats), il était déclaré avec la liste, donc une valeur inconnue était rejetée, mais l'absence et une propriété inconnue passaient. Le qualifiant du segment ICD/ISD est obligatoire en EDIFACT dans tous les MIGs, et la garantie côté sinistre (`$defs/Guarantee` de `evtRodGen`) portait déjà `required` sur le discriminant et une fermeture. Les quatre composants ne sont référencés que par `items: {$ref}`, jamais étendus par `allOf`, et aucun fragment d'extension 1xx à 6xx ne porte de fermeture concurrente. Préalable réglé en 8.21.3 : les valeurs des chaînes de dispatch et la liste sont désormais les mêmes noms X058, sans quoi la fermeture aurait rejeté les propriétés de branche des garanties 1xx/2xx/3xx/6xx.

### Corrigé

- **`perRodIcdGen.202301`, `perRodIsdGen.202301`** : `guaranteeType` déclaré en première propriété (`$ref guaranteeType_V1`, même description que `guarantee`), ajouté à `required` à côté de `netFractionalPremium`, `unevaluatedProperties: false` à la racine.
- **`guarantee.202701`, `subGuarantee.202701`** : `required: [guaranteeType]` et `unevaluatedProperties: false` à la racine. Le dispatch `if/then/else` interne reste évalué avant la fermeture, les propriétés des extensions passent.
- Aucun payload à modifier : les 19 garanties du corpus portaient déjà `guaranteeType`.
- Règles (`workflow/config/rules.md`) : RULE 106 reçoit une exception pour les discriminants et les obligations invariantes en EDIFACT ; RULE 116 retire `guarantee` des emplacements interdits et admet la fermeture des composants référencés uniquement par `items: {$ref}`, dispatch interne compris.

Vérifié 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages `min` et `full`, rapports `validation/` régénérés au 2026-09-16. Tests ciblés, quittance (M0304) et contrat (M0103) : `guaranteeType` absent, valeur inconnue et propriété inconnue rejetés dans la garantie comme dans la sous-garantie ; garanties nominales acceptées, y compris avec une propriété d'extension 1xx (`lifeAndDeathInsuranceMixed` + `lifeBenefitAmount`) ou 5xx (`cLMotor` + `insuredValueExcludingVat`) et le nouveau `heavyEnduringRain`. Effet de bord connu : quand une garantie est rejetée, le moteur Python remonte en plus une erreur `unevaluatedProperties` trompeuse sur l'objet de risque parent (branche conditionnelle en échec).

## [Published] — 2026-09-16 — `guaranteeType` reconstruit sur X058, le qualifiant du segment ICD

`registryVersion` passe à **`8.21.3`** — correctif côté JSON, DB inchangée en `8.21`.

### Constat

Le type de garantie JSON correspond au qualifiant du segment ICD, le data element X058 (240 codes, 206 actifs, une seule version). Le 2026-07 (`da22d24`) la liste avait été reconstruite sur la liste VALEUR **A574** version 4, d'où le nom `guaranteeType_V4`. Or aucune ligne MCI ne référence A574, et A574 a quatre codes de retard sur X058 : `971` à `974` (pluies persistantes, sécheresse, gel nocturne, verglas), créés le 2020-04-16 dans X058 et jamais ajoutés à A574. Ces quatre garanties n'étaient pas exprimables en JSON. Les noms techniques des deux listes divergent en outre sur 59 codes ; les enums de dispatch des composants garantie avaient été écrits avec les noms X058 et neuf seulement avaient été renommés à la main en juillet, les quatorze autres restaient inatteignables. Décision du 2026-09-16 : la source de la liste est X058.

### Corrigé

- **`guaranteeType_V4` → `guaranteeType_V1`** (version de X058) : 206 valeurs actives dans l'ordre des codes, noms dérivés du `LblTech` à initiale minuscule comme `objectQualifier_V1` (X052), libellés FR/NL de la base, suffixe `_code` conservé sur le doublon `guaranteedIncome_640` (280 garde le nom nu), comme dans la V4. Fichier V4 retiré. Ajouts : `heavyEnduringRain` (971), `drought` (972), `nightFrost` (973), `blackIce` (974).
- Six `$ref` repointés : `guarantee`, `subGuarantee`, `dptDamGen`, `evtRodGen`, `evtRod001`, `evtRod01x`.
- Neuf valeurs codées en dur reviennent à leur nom X058 dans `guarantee`, `subGuarantee`, `perRodIcdGen`, `perRodIsdGen` et les `const` de M0140 et M0151 ; les quatorze valeurs 1xx/2xx/3xx/6xx des chaînes de dispatch, jusqu'ici absentes de la liste, sont désormais atteignables sans changement.
- Payloads : `clMotor` → `cLMotor` (3), `clMaterialDamage` → `cLMaterialDamage` (1).

### Renommages (cassants), par code X058

| Code | Ancien nom (A574) | Nouveau nom (X058) |
| --- | --- | --- |
| 110 | `lifeInsurance_mixed_` | `lifeAndDeathInsuranceMixed` |
| 285 | `lossOfPilotsLicence` | `lossOfPilotLicence` |
| 312 | `stormHailAndHeavySnow` | `stormAndHailAndHeavySnow` |
| 316 | `naturalCalamity_specific_` | `naturalCalamitySpecific` |
| 317 | `naturalCalamity` | `naturalCalamityRatingOffice` |
| 322 | `additionalGuanrantees_fire_` | `additionalGuanranteesInFire` |
| 341 | `inundationFlood` | `inundationAndFlood` |
| 370 | `clGoods` | `cLGoods` |
| 380 | `guaranteedSalary_operationalLosses_` | `guaranteedSalaryOperationalLosses` |
| 382 | `economical_commercial_Loss` | `economicalCommercialLoss` |
| 394 | `assessmentCostsLossOfProfits` | `assessmentCostsOnLossOfProfits` |
| 400 | `clGeneral` | `cLGeneral` |
| 411 | `clFamily_kb_` | `cLFamilyRD` |
| 412 | `clExtensions` | `cLExtensions` |
| 416 | `clCustodian` | `cLCustodian` |
| 420 | `professionalCl` | `professionalCL` |
| 421 | `clExploitation` | `cLExploitation` |
| 422 | `clAfterDelivery` | `cLAfterDelivery` |
| 423 | `clProducts` | `cLProducts` |
| 424 | `clMaterialDamage` | `cLMaterialDamage` |
| 425 | `clInjured` | `cLInjured` |
| 426 | `clObjectsUnderCustody` | `cLObjectsUnderCustody` |
| 429 | `clCompanyAgentsAndRepresentatives` | `cLCompanyAgentsAndRepresentatives` |
| 430 | `clHunting` | `cLHunting` |
| 431 | `clOwnerHuntingGround` | `cLOwnerHuntingGround` |
| 432 | `roundUpOrDrives` | `cLRoundUpOrDrives` |
| 433 | `clGameWarden` | `cLGameWarden` |
| 438 | `clConsequentialNonMaterialDamages` | `cLConsequentialNonMaterialDamages` |
| 439 | `clNonMaterialDamages` | `cLNonMaterialDamages` |
| 441 | `clNeighbourlyNuisanceAcquiredByContract` | `cLNeighbourlyNuisanceAcquiredByContract` |
| 443 | `clToolsUnderCustody` | `cLToolsUnderCustody` |
| 510 | `clMotor` | `cLMotor` |
| 520 | `legalProtection_motor_` | `legalProtectionInMotor` |
| 551 | `fire_motor_` | `fireInMotor` |
| 552 | `theft_motor_` | `theftInMotor` |
| 553 | `windscreen_motor_` | `windscreenInMotor` |
| 554 | `naturalDisaster_motor_` | `naturalDisasterInMotor` |
| 556 | `deprivation_lossOfUse_` | `deprivationLossOfUse` |
| 558 | `vandalism_motor_` | `vandalismInMotor` |
| 559 | `clFunctioning` | `civilLiabilityFunctioning` |
| 613 | `laboursRisk` | `labourRisk` |
| 622 | `workRoute_extraLaw_` | `workRouteExtraLaw` |
| 623 | `laboursRisk_surplus_` | `labourRiskSurplus` |
| 711 | `fire_nonFlexaFspr_` | `fireInNonFlexaFireSpecialRisks` |
| 745 | `constructionCollapse_fspr_` | `constructionCollapseInFireSpecialRisks` |
| 746 | `stormAndHail_fspr_` | `stormAndHailInFireSpecialRisks` |
| 747 | `heavySnow_fspr_` | `heavySnowInFireSpecialRisks` |
| 800 | `hull_ofMeansOfTransport_` | `hullOfMeansOfTransport` |
| 803 | `allIn_transports_` | `allinTransports` |
| 804 | `litte` | `article6pt5` |
| 805 | `litti` | `article6pt6` |
| 808 | `salvagingRefloatingAndSearching` | `searchingSalvagingRefloating` |
| 840 | `passengersLegalLiability` | `clWithRespectToPassenger` |
| 841 | `admittedPAXLiability` | `clWithRespectToAdmittedPAX` |
| 912 | `allInBuildingSite` | `allinBuildingSite` |
| 915 | `suppliersGuarantee` | `supplierGuarantee` |
| 918 | `allInBuildingSiteDamagesToPreExistingProperty` | `allinBuildingSiteDamagesToPreExistingProperty` |
| 950 | `allIn` | `allin` |
| 968 | `legalAssistance_rd_` | `legalAssistanceRD` |

Vérifié 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages `min` et `full`, rapports `validation/` régénérés au 2026-09-16 ; toutes les valeurs codées en dur (312 occurrences, 116 distinctes) et toutes les valeurs des payloads appartiennent à la nouvelle liste. Tests ciblés : `cLMotor` avec une propriété de la branche 5xx accepté, `clMotor` rejeté, `heavyEnduringRain` accepté, `lifeAndDeathInsuranceMixed` avec `lifeBenefitAmount` accepté, `guaranteedIncome_640` accepté.

### À signaler au mainteneur de la base

- A574 (« Garantie », 2017) n'est utilisée par aucun MCI et a quatre codes de retard sur X058 ; soit l'aligner, soit la retirer.

## [Published] — 2026-09-16 — Textes libres : une chaîne par qualifiant FTX

`registryVersion` passe à **`8.21.2`** — correctif côté JSON, DB inchangée en `8.21`.

### Constat

Quatre propriétés étaient modélisées comme des tableaux d'items de 350 caractères, un item par segment FTX : `communicationText` (0..n), `communicationNonLegal` et `infraAnnualTerminationText` (0..3), `clauseFullText` (0..n) — 18 définitions dans 14 fichiers, alors que les 314 autres textes FTX à occurrence unique sont des chaînes de 350. Même nom, deux formes : `communicationText` était un tableau dans M0304/M0308 et une chaîne dans 31 autres messages. La norme, elle, pense un texte : la définition du segment FTX parle de « bien un texte (une suite de caractères) de 350 positions », la décision GTN du 13/03/2014 dit que des FTX consécutifs de même qualifiant forment un seul texte de 350 + 350 + … positions, et les conditions MCI disent « 0..3 presences (that is one text of 1050 characters) ». La découpe en 5 × 70 puis en segments de 350 est un fait de transport, à la charge du convertisseur, qui découpe déjà chaque item en X020 de 70.

### Règle

- Un qualifiant FTX donne une chaîne (`minLength` 1). `maxLength` = occurrences maximales × 350 quand le MIG borne (1050 pour 0..3), absent quand il dit 0..n.
- Les longueurs se comptent en caractères logiques, avant échappement EDIFACT : `?'`, `?+`, `?:`, `??` comptent pour un caractère (définition FTX de la base, conforme à ISO 9735). Aucune réserve à prévoir.
- Concaténation sans séparateur entre X020 et entre segments consécutifs.
- Structure en lignes (X102) : un retour à la ligne pour « nouvelle ligne » (11), une ligne vide pour « précédé d'une ligne vierge » (05), rien pour « suite » (08). Documenté dans la description de `clauseFullText`, seul texte où X102 est libre ; dans M0304/M0308, X102 est figé à 08.

### Corrigé

- `communicationText` → chaîne sans limite : M0304, M0308.
- `communicationNonLegal` → chaîne 1050 : M0304, M0308, `perRodIcdGen.202301`, `perRodIsdGen.202301`. `infraAnnualTerminationText` → chaîne 1050 : M0304, M0308.
- `clauseFullText` → chaîne sans limite : M0101, M0103, M0104Mod, M0104Rem, M0104Rex, M0109, M0114, M0118, M0122, M0131 ; description harmonisée (trois d'entre elles portaient « Clause text text »). Les quatre messages où FTX+053 est à occurrence unique (M0104Tft, M0104TftR, M0119, M0121) gardent la chaîne de 350.
- `clauseLiteral.202701` (utilisé par `guarantee` et `subGuarantee`) : `clauseFullText` passe de 512, valeur sans correspondance, à une chaîne sans limite (FTX+053 0..n dans ICDGen/ISDGen).
- Payloads : 16 tableaux dans 12 payloads `full` réécrits en chaînes. La règle de juillet (`dc1ce72`, `c20d3ac`), qui alignait `clauseFullText` sur l'occurrence par MIG avec un item par segment, est remplacée par celle-ci.

Vérifié 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages `min` et `full`, rapports `validation/` régénérés au 2026-09-16. Tests ciblés : `communicationNonLegal` de 1050 caractères accepté et de 1051 rejeté, forme tableau rejetée, `communicationText` de 2000 caractères accepté, `infraAnnualTerminationText` de 1050 accepté, `communicationNonLegal` de 1050 au niveau garantie accepté, `clauseFullText` de plus de 900 caractères avec retours à la ligne accepté et forme tableau rejetée.

### À faire côté site

- Convertisseurs : recoller les segments consécutifs sans séparateur (aujourd'hui les X020 sont recollés avec des espaces, un item de 350 ressort à 354), découper par 70 puis 350 caractères logiques, émettre et interpréter X102 selon la convention ci-dessus.

### Constaté, non corrigé

- Le MCI de M0304 décrit FTX+018 comme « a text with paragraphs indicated by X102 values » alors que le MIG y fige X102 à 08 : à signaler au mainteneur de la base.

## [Published] — 2026-09-16 — Montants : `amount` ou `indexedAmount` selon les composites du MOA

`registryVersion` passe à **`8.21.1`** — correctif côté JSON, DB inchangée en `8.21`.

### Constat

Signalé par un client sur M0304 : dans une garantie, `instalmentSurcharge`, `charges` et `commission` étaient des objets `{"amount": …}` alors qu'à la racine du message ce sont des chaînes. La règle est celle du composant `indexedAmount` lui-même (« utilisé partout où un segment MOA porte des informations d'indexation ») : un MOA qui ne porte que le composite C035 se projette sur la primitive `amount`, un MOA qui porte aussi C030/C031 (détails d'index, base d'index) sur `indexedAmount`. Vérification systématique sur les MIGs (vue éléments de `structure_mig`, 643 segments MOA des 53 messages et de leurs sous-MIGs) : les racines de message suivaient la règle, les fragments partagés avaient été typés uniformément en `indexedAmount`. 52 propriétés corrigées, 630/643 MOA cohérents après correction, le reste étant le cas de la franchise ci-dessous.

### Corrigé — `indexedAmount` → `amount` (38 propriétés, MOA à C035 seul)

- **`guarantee.202701`** et **`subGuarantee.202701`** (sous-MIGs ICDGen_202701 / ISDGen_202701) : `charges` (MOA+016), `chargesAndCosts` (018), `commission` (015), `costs` (017), `estimatedAcquisitionCostsNonMotorGuarantees` (210), `estimatedAdministrationCostsNonMotorGuarantees` (211), `instalmentSurcharge` (039), `motorLiabilityMarketingCosts` (163), `otherCostsAddedToNetPremium` (105), `technicalCosts` (167), `technicalOrPurePremium` (061). 18 messages du domaine contrat.
- **`perRodIcdGen.202301`** (PER_ROD_ICDGen_202301) : `charges`, `commission`, `costs`, les deux estimations, `instalmentSurcharge`, `otherCostsAddedToNetPremium` ; **`perRodIsdGen.202301`** : les mêmes plus `netPremiumFractioned` (212). M0304 et M0308. La racine de ces messages était déjà conforme et ne bouge pas.
- **`perRod01x.202701`** : `maximumInsuredAmount` (MOA+004 sans index dans PER_ROD01x_202701 ; il reste indexé au niveau garantie). Description ajustée.
- Aucun payload n'exerçait ces propriétés au niveau garantie.

### Corrigé — `amount` → `indexedAmount` (14 propriétés, MOA à C030/C031)

- **`riskObjectCommon.202701`** (RODGen_202701) : `maximumInsuredAmount` (004), `minimumPremium` (236), `invoicedAmount` (046), `invoicedAmountExcludingVat` (187).
- **`partyPhysicalPerson.202701`**, `financialStatement[]` (PTY003PP_202701, MOA+199 à 207) : les 9 `investmentsIn…Amount`.
- **`M0131.202701`** racine : `totalAcquisitionCommission` (MOA+030 indexé à la racine, comme dans M0103 ; celui du sous-agent RPT+212 reste `amount`).
- Payloads : 177 valeurs converties en `{"amount": …}` dans 19 payloads `full` du domaine contrat.

Vérifié 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages `min` et `full`, rapports `validation/` régénérés au 2026-09-16. Tests ciblés : garantie M0304 avec `instalmentSurcharge`, `charges`, `commission` en chaîne acceptée, en objet rejetée ; bâtiment `perRod01x` avec `maximumInsuredAmount` en chaîne accepté ; objet de risque contrat avec `maximumInsuredAmount` en chaîne rejeté, en objet indexé complet accepté ; payloads M0103 et M0131 convertis acceptés. Audit MIG rejoué après correction : 630/643 MOA cohérents, les 13 restants étant les occurrences de `deductibleAmount` et les 9 montants d'investissement de PTY003PP vérifiés à la main.

### Constaté, non corrigé

- **`deductibleAmount`** (MOA+033) dans `evtRodGen`, `evtRod001`, `evtRod01x` reste `indexedAmount` : l'index est présent dans les sous-MIGs EVT_ROD*, dans M0202 et EvCDonClaim, mais absent au niveau ICD des MIGs M0205, M0206, M0210 et M0211. Incohérence de la base à signaler au mainteneur.
- **`catalog.json`** (généré le 2026-08-05 par l'ingestion du site) ne connaît pas le passage en 202701 de 11 messages, dont M0304 et M0308, ni les fichiers 202701 des fragments dommages ; à régénérer côté site.

## [Published] — 2026-09-08 — Base 8.21 et compléments de la 8.20

`registryVersion` passe à **`8.21.0`**, `dbVersion` à `8.21` (base du 2026-09-07).

### Périmètre réel de la mise à jour

Le diff `20260908_tb2_update_to_tb2.sql` (16 tables) ne porte pas que le changement annoncé en 8.21. La ligne 8.20 de `VERSION_TB2` a été **réécrite** (datée 2026-08-26) avec des changements absents de sa version du 2026-08-11 : (E)ROD090 animal (RFF+126, RFF+061 relibellé, ATT+4132 refondu), tags XML PAT+005 et RLE+061, M0151/M0213/M0421 dans l'enveloppe, (E)ROD020 FTX+044 au niveau 0, X912 valeur 9704. La note de version d'une base n'est donc pas stable : c'est le diff complet qui fait foi.

### Corrigé — listes

- **`animalType_V1` → `V2`** (ATT+4132, liste version 2 dans ROD090 v3 / EROD090 v2, release 202701) : les 4 catégories (`petAnimal`, `riddenAnimal`, `exoticAnimal`, `dangerousAnimal`, `Datdel` 2027-01-01) laissent place à 5 espèces explicites, `dog`, `cat`, `horse`, `rabbit`, `parrot` (créées 2026-08-25, décision GTN du 12/08/2026). Fichier V1 retiré, `rod090.202701` en était le seul consommateur.
- **`mpbCodeInsurerOrigin_V17` → `V18`** (CMPB) : la base a retiré `84`/`85` de la v17 et créé une v18 à 22 valeurs. Le fichier V17 du registre portait déjà ces 22 valeurs (ajout 8.19) : renommé, `$id` et description alignés, `M0124`/`M0126` repointés. Aucune valeur ne change.
- **`exchangeUnitActionCoded_V1`** (X912) : ajout de `9704` `techOpBmsBepOnly` « OT, BMS BEP only », valable dès le 2026-08-26, inséré en ordre de code entre `9703` et `9710`. 217 valeurs.

### Corrigé — `rod090.202701` (animal)

- `registrationNumber` → **`chipNumber`** : RFF+061 relibellé « Numéro de microchip » (tag XML `ChipNumberReference`), définition réécrite d'après `A_DE_DESCRIPTION` (identifiant unique de la puce, 15 chiffres en général). Renommage cassant ; aucun payload n'exerce l'objet animal.
- **`passportNumber`** ajouté : RFF+126 « Numéro de passeport », unité `reference`, définition d'après la base.
- `animalType` → liste V2, description ajustée.

Vérifié 2 moteurs : 54/54 messages min et full ; objet animal nominal accepté via `riskObject.202701` ; `petAnimal`, `registrationNumber` et propriété inconnue rejetés ; `techOpBmsBepOnly`, `sentDigitalPreferenceApplied` (V18) et `parrot` (V2) acceptés. Rapports `validation/` non régénérés.

### Sans effet sur le JSON, vérifié

- **BIN dans CURRAC**, seul point de la note 8.21 : `A_ENSEMBLE_LAYOUT` autorise le segment BIN dans l'unité d'échange Current Account. Aucun MIG M07xx n'en déclare dans `MCILines` ; rien à modéliser tant qu'un message ne l'utilise pas.
- **Tags XML PAT+005 / RLE+061** (`SettlementCompensationInKind`, `ExternalRoleProviderRepairInKind`) : corrections `EDI2XML` côté XML ; les noms JSON viennent du mapping consolidé et ne bougent pas.
- **`Package` DOC+007** ajouté dans `MCILines` pour M0104Rem/Tft/TftR/Rex : `policyPackage` (`DocumentGroupPolicy`) y est déjà modélisé.
- **M0151, M0213, M0421 dans l'enveloppe 202701** : `compatibility.json` et `schemaRouter` les routaient déjà (M0151_202701, M0213_202201, M0421_200601), conformes à la liste `Includes` de `ENV_MESS_202701`.
- **(E)ROD020 FTX+044 niveau 1 → 0** : `locationDescription` est déjà à la racine de `rod020.202701`.
- **ROD060 / EvCROD060 202601** : la base a inséré a posteriori une version 202601 (ROD060 v3, EvCROD060 v2, avec GIS+A09Y) et renuméroté 202701 en v4 / v3. Le registre ne porte qu'un fichier par composant ; `rod060.202701` correspond ligne pour ligne à la v4. Pas de fichier 202601.
- **261 mises à jour `MCIsTitle`** (244 passages en statut 3, dates de dépréciation) : les 53 entrées de `compatibility.json` comparées à la base vivante, 0 écart.
- **`MigComm`** M0302/M0303/M0307 (unicité du numéro de quittance) : le registre ne reprend pas les commentaires de MIG.

### Constaté, non corrigé

- `MCILines` enregistre RFF+126 sous ROD090 **version 2** (release 200701) avec l'`Id` 1170, qui est celui de la v3 ; `Main`/`Segment` de `ROD090_202701` et la note de version le placent bien en 202701. Incohérence de saisie à signaler au mainteneur de la base.
- `rod020.202701` : `widthInMm` est exprimé en mètres (QTY+026, unité 008) ; le nom devrait être `widthInM`, comme `lengthInM`.
- `exchangeUnitActionCoded_V1` : la dernière valeur `objectThingType)` porte une parenthèse fermante héritée du `LblTech` de la base (X912). À corriger à la source.

## [Published] — 2026-09-08 — Listes officielles : 5 fichiers manuels régénérés depuis la base

`registryVersion` passe à **`8.20.1`** — correctif côté JSON, DB inchangée en `8.20`.

### Constat

Cinq listes de `lists/official/` ne sortaient pas du pipeline : le commit `8df5a90` du 2026-07-07 (dépôt workflow) les avait remplacées par des fichiers fournis à la main via un dossier `official/temp/` jamais commité — `adrClassesCode_V1`, `divVehicleTypeCode_V7`, `fuelCode_V8`, `specialNumberPlateCode_V4`, `vehicleCategoryCode_V2`. Comparées à la base vivante (`VERSION_TB2` 8.20 du 2026-08-11) :

- **`adrClassesCode_V1`** : 16 valeurs contre 13 en DB (`VALEUR` 5213). `21`/`22`/`23` remplaçaient la classe `2` (Gaz, non subdivisée en DB) et `9A` « Lithium Ion Batteries » n'existe pas en DB. Ce sont les divisions ADR 2.1/2.2/2.3 et le modèle d'étiquette n° 9A de l'ADR 2017, pas des valeurs Telebib ; libellés de style placards US (« Poison gases », « Dangerous when wet ») sur 9 des 12 codes communs.
- **Les 4 autres** : valeurs identiques à la DB (hors `Datdel`), mais titres = `LblTech` PascalCase (`CarWithMultipleUsagesM1`, `_small_TruckOrTractor`, `International_eu_`) au lieu du libellé anglais `Lbl-4` porté par les 9 autres listes officielles.

Aucun payload n'exerce `adrClassesCode` ; les 4 autres listes ne changent pas de valeurs.

### Corrigé

Les 5 fichiers sont réécrits depuis la base selon le patron de `3701f44` : `const` = `VALEUR.Valeur`, `title` = `VALEUR.Lbl-4`, filtre `Datdel IS NULL`, ordre DB ; titre de schéma PascalCase, description « Telebib2 code list '…' — version N. » suivie de `CODE_DESCRIPTION.Lbl_4`, `description_i18n` = `CODETELEBIB.Lbl-1`/`Lbl-2`. Versions de liste confirmées par `MCILines` : 5003 v7, 500G v2, 500J v4, 5015 v8, 5213 v1.

| Liste | Avant | Après |
| --- | --- | --- |
| `adrClassesCode_V1` | 16 valeurs, 4 absentes de la DB | 13 valeurs = DB |
| `divVehicleTypeCode_V7` | 58, titres `LblTech` | 58, titres `Lbl-4` |
| `fuelCode_V8` | 26, titres `LblTech` | 26, titres `Lbl-4`, ordre DB |
| `specialNumberPlateCode_V4` | 21, titres `LblTech` | 21, titres `Lbl-4` |
| `vehicleCategoryCode_V2` | 7, titres `LblTech` | 7, titres `Lbl-4` |

Validé 2 moteurs (python-jsonschema 4.23.0, jsonschema.net 7.0.0.0) : 54/54 messages, min et full ; contre la liste elle-même, `9A`/`21`/`22` rejetés et `2`/`41`/`9` acceptés. Rapports `validation/` non régénérés — seule la date y changerait.

### Corrigé — `rod001.202701` : fermeture des objets imbriqués

La racine du véhicule est fermée par `riskObject.202701` (`unevaluatedProperties: false` au niveau externe de chaque branche du `oneOf`), mais ce mot-clé ne descend pas dans les objets déclarés inline : `propulsionUnits[]` (groupe moteur, DB 8.19), `driver[]` et l'extension `driver[].identityCard` (unité `document`) acceptaient une propriété inconnue sur les deux moteurs. Fermés selon ADR-010 : `additionalProperties: false` sur les deux objets inline, `unevaluatedProperties: false` au niveau externe du `allOf` pour `identityCard` (Pattern A, l'unité `document` restant ouverte). Vérifié contre `rod001` sur les deux moteurs : propriété inconnue rejetée aux trois endroits ; véhicule nominal, conducteur et `identityCard` complète (`documentIdentifier`, `documentNumber`, dates de validité) acceptés ; 54/54 messages min et full inchangés. Aucun payload n'exerce `driver[]` de `rod001`.

### Corrigé — fermeture des objets imbriqués des 9 autres fragments ROD

Même défaut que sur `rod001`, confirmé site par site par injection d'une propriété inconnue (banc par pointeur JSON sur le moteur Python du registre) : 24 sites l'acceptaient.

- `additionalProperties: false` sur 21 objets inline : `evtRod001` (`vehicleMakeModelType`), `evtRod01x` (`householdContent[]`), `rod002` (`subobjectAccessories`), `rod003` (`homePort`, `shipyard`, `propulsionUnit`), `rod009` (`driver[]` et ses sous-objets déclaratifs `hasConvictions`, `hasDrivingLicenceBeenTerminated`, `isInsuranceRefusedCancelledOrContinuedUnderConditions`, `hasPreventiveMeasuresTakenForTheDriver`, `isLiabilityClaimsInReferencePeriodDeclared`), `rod01x` (`hasPreventiveMeasuresTakenForTheBuilding`, `syndic`, `executedWork[]`, `executedWork[].architect`), `rod04x` (`insured[]`), `rod05x` (`insured[]`, `executedWork[]`, `executedWork[].architect`), `rod070` (`insured[]`).
- `unevaluatedProperties: false` au niveau externe du `allOf` (Pattern A, ADR-010) sur 3 extensions de l'unité `document` : `rod002.insuranceCertificate`, `rod003.navigationCertificate`, `rod009.driver[].identityCard`.
- `rod009.driver[].drivingLicence` référençait à nu la base `licence.202701`, ouverte par construction : passé en `allOf[$ref licence]` + `unevaluatedProperties: false` externe, même patron que `driverLicence`, `aeronauticalLicence` et `nauticalLicence`.

Après correction : 25/25 sites rejettent une propriété inconnue, les instances nominales des extensions (`greenCard`, `certificateOfNavigability`, `identityCard`, permis sur base `licence`, sous-objets déclaratifs du pilote) sont acceptées, et 54/54 messages min et full passent sur les deux moteurs. Les payloads couvrent `building` (rod01x), `contents`, `trailer` (rod002) et `tractorVehicle` ; `vessel`, `aircraft`, `insured[]` et `executedWork[]` ne sont exercés que par le banc.

### Corrigé — descriptions des déclarations conditionnelles (`rod009`, `rod01x`)

Les six objets « question + détail » du pilote (`rod009` : `hasConvictions`, `hasDrivingLicenceBeenTerminated`, `isInsuranceRefusedCancelledOrContinuedUnderConditions`, `hasPreventiveMeasuresTakenForTheDriver`, `isLiabilityClaimsInReferencePeriodDeclared`) et du bâtiment (`rod01x` : `hasPreventiveMeasuresTakenForTheBuilding` et sa propriété `renovatedComponents`) annonçaient « if false, … must be null ». Le schéma impose en réalité l'**absence** du détail : `if {answer: false} then {<détail>: false}`, un schéma booléen `false` qui rejette toute valeur, `null` compris (RULE 131). Formulation alignée sur le comportement dans les trois langues : « must be absent » / « doit être absent » / « mag niet aanwezig zijn ». 21 chaînes, aucune contrainte modifiée ; 54/54 messages inchangés.

### Constaté, non corrigé

- `licence.202701` reste ouverte à sa racine, par conception (ADR-005 : base composée en `allOf[$ref]` par `driverLicence`, `aeronauticalLicence` et `nauticalLicence`, toutes fermées au niveau externe). Tous ses sites de consommation sont désormais fermés.
- `rod009.driver[].drivingLicence` (« brevet de pilote ») référence la base générique `licence` alors que `aeronauticalLicence.202701` existe et l'étend avec les catégories aéronautiques. Choix de modélisation à trancher par le groupe de travail ; la fermeture appliquée ne le préjuge pas.
- `evtRod01x.$defs.PartyCreditor.partyIdentification` est un tableau contraint par `allOf[contains…]` : pas un objet, rien à fermer.
- Balayage des 263 listes `telebib/` contre la base vivante : valeurs concordantes, à une exception près — `guaranteeType_V4` porte 202 valeurs contre 206 actives pour X058.

## [Published] — 2026-08-25 — Versioning aligné sur la base Telebib2

`registryVersion` passe de `0.0.1` à **`8.20.0`** et un champ `dbVersion` est ajouté à `compatibility.json`.

### Pourquoi

La numérotation `0.x` ne disait rien de ce que le registre reflète. La version de la base — seule source de vérité des MIG et des listes — le dit exactement. La 8.20, datée du **2026-08-11**, porte un unique changement (X940 : valeur `JS` créée pour la norme JSON, `J1` relabellisé JSON → JSIfact, tag XML `Jsifact`), appliqué par `869d384`. Les trois changements de la 8.19 le sont également : `01d9468` (GIS+A09J sur M0124), `718d53d` (groupe moteur ROD001), `a0beece` (ROD090 animal).

### Le tag CalVer `202701` est abandonné

Le plan précédent prévoyait de basculer le dépôt sur un tag `202701` au go-live. C'était une erreur de catégorie : le registre ne *porte* pas une release, il en **contient neuf** en même temps — `202701` (40 MIG), `202601` (4), `202301` (2), `201901` (2), puis `202401`, `202201`, `202101`, `201510`, `200601` — toutes en `status: active`. Nommer l'ensemble d'après l'une d'elles aurait cessé de tenir dès l'arrivée de `202801` aux côtés de `202701`, qui ne disparaît pas pour autant.

`releaseTarget` est conservé, mais comme information sur la release visée par les travaux en cours — plus comme future version du dépôt.

### Conséquence

Le saut `0.0.1` → `8.20.0` est à sens unique : un consommateur qui épinglerait `0.0.x` doit se déplacer. Le registre étant en `pre-release` et sans consommateur connu épinglant cette plage, l'impact est nul aujourd'hui — mais le changement est signalé ici plutôt que laissé à la lecture d'un champ.

## [Published] — 2026-08-18 — Reliquat du balayage 2026 : deux listes

Derniers changements datés 2026 non documentés par les pages `TempText`, remontés par le balayage DB et confirmés indépendamment par la comparaison des qualifiants.

### `indexTypeCoded_V1` — `f6c09e0`

Ajout des deux bases d'indexation créées le **2026-02-17** : `consumerBase2025` (X024+L02) et `healthBase2025` (X024+M02). Noms d'`EDI2XML`, libellés d'`A_DE_QUALIFIANT`. Aucun retrait, pas de bump — X024 n'a pas de version de liste, ses qualifiants sont versionnés par `Datdel`.

Un rapport antérieur donnait cette liste à 38 valeurs contre 63 : c'était faux. 63 est le total d'`EDI2XML`, qui n'a pas de marqueur de suppression ; croisé avec `A_DE_QUALIFIANT`, cela donne 40 actifs, et l'écart réel était bien de 2.

### `documentQualifier_V1` — `010deca`

Changements du **2026-03-03** : 8 types de document ajoutés, 2 retirés.

| Code | Valeur | Libellé |
| --- | --- | --- |
| 158 | `managmentRegulations` | Règlement de gestion |
| 159 | `keyInformationDocument` | DIC |
| 160 | `insuranceProductInformationDocument` | DIPA |
| 161 | `sustainabilityInfoSheet` | Fiche info durabilité |
| 162 | `financialInfoSheet` | Fiche info financière |
| 163 | `infoSheet2ndPillar` | Fiche info 2e pilier |
| 164 | `infoSheetDeathInsurance` | Fiche info assurance décès |
| 165 | `solidarityRegulation` | Règlement de Solidarité |

Retraits : `precontractNonLife` (140) et `precontractLifeOrInvestment` (141), aucun des deux présent en payload.

**Choix de nommage** : `EDI2XML` préfixe tout qualifiant de document par `Document`, et les 126 valeurs existantes de la liste retirent déjà ce préfixe. Les 8 nouvelles sont donc ajoutées sous la même forme, plutôt que d'introduire une minorité préfixée. La faute `Managment` (158) est conservée, elle est portée par les deux sources. 134 valeurs au total, égal au nombre de qualifiants actifs en DB.

### Constaté, non corrigé

Cinq divergences de nommage **pré-existantes** sur `documentQualifier` : `_80PercentRulingCalculus`, `consentFormClaim`, `europeanAccidentNotificationDocument`, `pOIInsurid` et `pre-contractualInformationOnInsurer`, contre `eightyPercentRulingCalculus`, `consentClaim`, `europeanAccidentNotification`, `poiInsurid` et `precontractualInformationOnInsurer`. La dernière est une nouvelle occurrence du motif « tiret de l'ancienne nomenclature », déjà vu sur `co-owners` et `Re-opened`.

## [Published] — 2026-08-18 — Format des fichiers de liste

Balayage des 277 fichiers de liste sur trois défauts de forme : absence de `x-enum-labels`, clés de libellé désynchronisées de l'enum, et codes transport-layer dans les descriptions. **Aucune valeur d'enum n'est touchée** — les valeurs relèvent du groupe de travail.

### Corrigé — `c7a65dc`

- **`lossQualifier_V1`** : aucun `x-enum-labels`, et une description nommant un segment et un élément de donnée. Libellés repris de `A_DE_QUALIFIANT` X074, description ramenée au patron maison.
- **`multimediafileTypeCode_V1`** : description nommant le segment MMD.
- **`movementDueToPerequation_V1`** : la clé de libellé `indexationRefused` ne correspondait à **aucune** valeur de l'enum — la seconde valeur n'avait donc aucun libellé. Clé alignée sur la valeur existante.

Le balayage est propre par ailleurs : 0 liste sans libellés, 0 désynchronisée, 0 code EDI en description. `adrClassesCode` mentionne ADR mais il s'agit du traité sur les marchandises dangereuses, pas du segment.

### Constaté, non corrigé — niveau valeur

- **`movementDueToPerequation_V1`** : la seconde valeur du registre est `indexationRefused_returnToFormerSituation`, la DB porte `IndexationRefused_returnToFormerSituation_` avec un **underscore final**. Et le libellé est tronqué : « Refus d'indexation » contre « Refus d'indexation (retour à la situation antérieure) » en DB, idem en néerlandais.

## [Published] — 2026-08-18 — Point 1 : vocabulaire des discriminants (constat)

Comparaison des 21 listes du registre adossées à un DE qualifiant. **Aucune valeur n'est modifiée** : réécrire des valeurs de liste impacte les consommateurs et relève du groupe de travail — règle déjà posée pour la catégorie C en juillet.

### La source, qui n'est pas celle qu'on croit

Le nom d'une valeur de qualifiant se lit **par qualifiant** :

1. `EDI2XML.XMLTag` pour le couple (`EDIIdentifier`, `EDIQualifier`) — c'est la couche de nommage ;
2. à défaut seulement, `A_DE_QUALIFIANT.LblTech`, dont il faut retirer le suffixe de code (`Terrain_020` → `terrain`).

Aucune des deux tables n'est exhaustive et il faut les combiner : `X927` a 20 de ses 22 qualifiants dans `EDI2XML`, les 2 autres (`SendingBCENumber_60`, `SendingFSMANumber_70`) n'existent que dans `A_DE_QUALIFIANT`.

### Corrections d'un rapport antérieur

Trois « écarts » signalés précédemment n'en sont pas — ils venaient d'une comparaison faite sur la mauvaise table :

- **`objectQualifier`** est conforme (40/40). Le `landPlot` / `travel` / `individualPersonRiskObject` du mapping nomme le groupe ROD+xxx en tant que conteneur, pas la valeur du discriminant.
- **`codeListIdentifier`** est conforme : `EDI2XML` donne bien `telebibValue`, et non le `tB2Value` déduit de `A_DE_QUALIFIANT`.
- **`senderTypeCoded` / `recipientTypeCoded`** sont conformes, 22 valeurs chacune. Il n'y a **pas** de collision de noms : `EDI2XML` distingue `SendingInsuraneCompany` (X927+2) de `SendingCompany` (X927+8). **La faute de frappe « Insurane » est celle de la DB** ; le registre la reproduit fidèlement et doit la conserver.

### Cause racine d'une partie des écarts

Quand `EDI2XML` et `A_DE_QUALIFIANT` donnent des noms différents pour un même qualifiant — 12 cas sur les 21 listes — le registre a suivi **`EDI2XML` 3 fois et l'ancienne nomenclature 9 fois**. Ces 9 cas expliquent intégralement les écarts de trois listes :

| Qualifiant | Registre (ancienne nomenclature) | `EDI2XML` |
| --- | --- | --- |
| X912+0119 | `contractNewBusinessRe-opened` | `contractNewBusinessReOpened` |
| X912+9900 | `objectThingType)` | `objectThingType` |
| X925+001 | `replyRecord` | `replyRecordEnvelope` |
| X925+002 | `logdeal` | `logdealEnvelope` |
| X925+003 | `bordereau` | `bordereauEnvelope` |
| X925+004 | `as2ReservedResponseRecord` | `as2ReservedResponseEnvelope` |
| X925+005 | `currentAccountIncludingTotalscheck` | `currentAccountIncludingTotalscheckEnvelope` |
| X925+006 | `claimsCertificate` | `claimsCertificateEnvelope` |
| X931+T | `authorisationProblem-NoAnswerToCorrespondent` | `authorisationProblemNoAnswerToCorrespondent` |

La parenthèse parasite de `objectThingType)` et le tiret de `Re-opened` viennent donc du `LblTech` (`ObjectThingType)_9900`, `ContractNewBusinessRe-opened_0119`) ; `EDI2XML` est propre dans les deux cas.

**`exchangeUnitActionCoded_V1` vérifiée en détail** : 216 valeurs au registre pour 216 qualifiants actifs, **214 conformes à `EDI2XML`**, aucun doublon, aucun qualifiant supprimé publié par erreur. Les 19 valeurs d'`EDI2XML` absentes du registre sont les 19 qualifiants marqués supprimés dans `A_DE_QUALIFIANT` — `EDI2XML` n'a pas de marqueur de suppression et les conserve. Le registre a donc raison de les exclure.

### La source dépend du type de liste

Pour un discriminant de **segment**, le nom se lit dans `EDI2XML` sous le **mnémonique du segment**, pas sous le X-DE : `DAM+998 → LossGeneric → lossGeneric`, `ACT+001 → ActionManagementAct`, `MMD+001 → JpegDatafile`, `ROD+009 → ObjectInsuredAircraft`. C'est ce qui a fait passer deux listes de « divergentes » à conformes :

- **`lossQualifier` : conforme** (5/5 face à `DAM`).
- **`multimediafileTypeCode` : conforme** (12/12 face à `MMD`), **`tiffDatafile` compris** — `MMD+002` existe bien ; seul le X-DE `X095+002` est marqué supprimé, ce qui n'est pas la même chose.

### Deux questions de gouvernance, pas des défauts

`EDI2XML` préfixe les qualifiants de segment (`Loss…`, `Action…`, `ObjectInsured…`, `…Datafile`). **Le registre garde ce préfixe pour DAM et MMD, mais le retire pour ROD et ACT** — où il suit `A_DE_QUALIFIANT` :

| Liste | Registre | `EDI2XML` | Volume |
| --- | --- | --- | --- |
| `objectQualifier` | `aircraft`, `animal`, `terrain`… | `objectInsuredAircraft`, `objectInsuredAnimal`… | **40 valeurs** |
| `actionQualifier` | `managementAct`, `rating`… (mais `actionGeneric`) | `actionManagementAct`, `actionRating`… | **8 valeurs** |

Trancher en faveur d'`EDI2XML` renommerait 48 valeurs, dont le discriminant le plus utilisé du registre (`objectQualifier`, 71 occurrences en payload et un `const` dans chaque fragment ROD). Trancher en faveur de la forme nue rendrait `lossQualifier` et `multimediafileTypeCode` non conformes. **Le registre est aujourd'hui incohérent avec lui-même** : c'est la vraie question à porter au groupe de travail.

### Le motif « ancienne nomenclature » — 10 valeurs, 4 listes

Là où `EDI2XML` et `A_DE_QUALIFIANT` divergent, le registre a suivi l'ancienne nomenclature 9 fois sur 12. Une dixième occurrence a été trouvée hors des 21 listes de qualifiants :

| Qualifiant | Registre | `EDI2XML` |
| --- | --- | --- |
| X912+9900 | `objectThingType)` | `objectThingType` |
| X912+0119 | `contractNewBusinessRe-opened` | `contractNewBusinessReOpened` |
| X925+001…006 | `replyRecord`, `logdeal`, `bordereau`, `as2ReservedResponseRecord`, `currentAccountIncludingTotalscheck`, `claimsCertificate` | idem **+ `Envelope`** |
| X931+T | `authorisationProblem-NoAnswerToCorrespondent` | `authorisationProblemNoAnswerToCorrespondent` |
| X036+039 (`title`) | `co-owners` | `coOwners` |

Les trois anomalies typographiques — parenthèse parasite, tirets — viennent toutes du `LblTech` (`ObjectThingType)_9900`, `ContractNewBusinessRe-opened_0119`, `Co-owners_039`) et sont propres dans `EDI2XML`.

### Une troisième famille de sources

**`isVehicleImmobilised_V1` est conforme** (3/3). Ses valeurs ne viennent ni d'`EDI2XML` ni d'`A_DE_QUALIFIANT` mais de la table `VALEUR`, code `CP12` : `Yes` « Oui - chez le réparateur », `No` « Non », `Yes_3` « Oui - ailleurs ». Le `yes_3` du registre est la désambiguïsation portée par la DB elle-même, et les libellés fr/nl correspondent.

C'est la démonstration qu'il existe **trois familles de sources** selon le type de valeur — qualifiant de segment, qualifiant de X-DE, liste de codes `VALEUR` — et qu'interroger la mauvaise conduit à conclure à un écart inexistant.

### Renvoyé au chantier « reliquat du balayage 2026 »

**X015 `documentQualifier`** (128 contre 134) et **X024 `indexTypeCoded`** (38 contre 63).

## [Published] — 2026-08-18 — Passe de fidélité DB ↔ registre

Recherche systématique des écarts entre le registre et la DB, motivée par quatre défauts trouvés par hasard lors des lots précédents (`YU`, `FTX+061`, `guaranteeType`, `legalFormCode`). Cinq sondes croisant les 1092 mappings `c66e3_telebib_edi2json`, les 2221 références de liste de `MCILines` (colonnes `Code list identifier` / `Code list version`), `A_DE` et `CODETELEBIB` avec l'inventaire complet des propriétés et des `$ref` du registre.

Le lien exact est : propriété registre → `json_tag` du mapping → `UN/EDIFACT Rep` de `MCILines` → liste DB + version. Attention au parsing : `UN/EDIFACT Rep` porte parfois un chemin (`PTY+003 - ATT+3103`), et une clé naïve fait chuter la couverture de moitié.

### Corrigé

- **5 fichiers de liste étiquetés `V1` mais contenant la V2 — `573cc55`** : `typeOfClienteleCode` (A506), `typeOfPolicyPackageCode` (A505), `typeOfQuotationCode` (A071), `previousBonusMalusGrade` et `referenceBonusMalusGrade` (tous deux liste 5300). Contenus diffés valeur par valeur : identiques à la V2 dans les cinq cas, donc renommage et non changement de contenu. Les deux derniers partagent la liste 5300 avec `appliedBonusMalusGrade`, déjà correctement en V2 — la même liste était publiée sous deux numéros de version selon le fichier.
- **M0216, 4 noms multimédia divergents — `71de731`** : `multimediaFileName`, `contentTransferEncoding`, `dataStringLength`, `dataString` alignés sur `multimediafileName`, `mIMElikeContentTransferEncoding`, `datastringLength`, `datastring`. `A_DE` tranche (X094, X096, X097, X098) : le composant partagé était conforme, la copie inline de M0216 ne l'était sur aucun des quatre.

### Remonté, non corrigé — décision requise

- **Vocabulaire des discriminants** : une vingtaine de valeurs divergent du `json_tag` du mapping — `terrain`/`landPlot`, `personIndividual`/`individualPersonRiskObject`, `familyPrivate`/`familyPrivateLifeRiskObject`, `groupCarryingOutAnActivity`/`associationActivity`, `trip`/`travel`, `machinesAndAppliances`/`machineryAndAppliances`, `lossMaterial`/`materialDamage`, `lossPhysical`/`bodilyInjury`, `lossFinancial`/`financialLoss`, plus les 11 valeurs de `multimediafileTypeCode` (`pdfDatafile` contre `pdf`). C'est la « catégorie C » de l'audit de juillet : le registre suit le `xml_tag`, le mapping donne le `json_tag`. Même classe que la décision prise sur `guaranteeType`.
- **`naceCode` (ATT+3103)** : marqué liste officielle en DB (`cli=3103`) et présent dans M0205/M0206 v16, mais le registre le `$ref` vers `attribute` **sans restriction** — la valeur est libre, et aucun fichier de liste 3103 n'existe.
- **`sanctions_V2`** : le registre publie un enum de 2 valeurs alors que `RDT+A1D1` n'a **aucune liste de codes** en DB.
- **`segmentationCriterion_V1`** : fichier de liste **vide** (0 valeur). Confirme le constat de juillet — c'est une chaîne libre en DB. Un fichier de liste sans valeurs ne contraint rien et induit en erreur.
- **M0216** duplique en ligne le composant `multiMediaDatafile` au lieu de le référencer. Seuls les noms sont corrigés ; la déduplication est un changement de structure.

### Sondes propres

- **245 / 252** références de liste vérifiables concordent avec la version DB (les 7 écarts sont les 5 corrigés plus `sanctions` et `segmentationCriterion`).
- **0 écart** sur les 24 mappings marqués `changed_to_boolean = Y` : toutes les propriétés concernées sont bien booléennes.
- **14 / 16** mappings `official_list = Y` pointent vers `lists/official/` ; les 2 restants sont `naceCode` (ci-dessus) et `naceBel2008Code` (retiré au 2027-01-01, non modélisé — normal).
- **0 liste orpheline** : 277 / 277 fichiers de liste sont référencés.
- **5 `json_tag` portés par plusieurs `tag+qual`** — tous bénins : noms de conteneurs pluriels (`actions`, `guarantees`, `riskObjects`, `damagedObjects`) et `countryCode` porté par `att+519b` et `x008`.
- Faux positifs écartés après vérification : `formula` et `profession` au singulier (le pluriel du mapping désigne le groupe répétable, les MCI courants utilisent `IFD+xxx` et `PFN+001`), et `numberOfPolicies` / `hasClaimsHistory` (portés uniquement par des MIG non modélisés ici).

## [Published] — 2026-08-18 — Alignement de versions et corrections de listes

Suite du lot 2026. `MCIsTitle` est adoptée comme registre de versions faisant autorité (`Version` = x944, `Release` = millésime, vérifié contre `compatibility.json`), et `MCILines` comme oracle de cardinalité, de conditions et de version de liste par élément — c'est elle qui a permis de rattraper l'erreur ROD001. 108/108 payloads verts après chaque chantier.

### 1. Réalignement des composants partagés

- **10 composants en retard → 202701 — `4f72c4a`** : `dptDam001`, `dptDamGen`, `dptDamDod001`, `dptDamDod030`, `dptDamDodGen`, `evtRod001`, `evtRod01x`, `evtRodGen`, `perRod01x`, `perRodGen`. Recalage d'estampille uniquement : le diff `MCILines` entre version courante et version cible ne montre **aucun élément ajouté**, les bumps étant portés par l'élargissement ADR déjà appliqué dans `address.202701`. La seule suppression (« Qualité de l'adresse eMail », retirée de DPTDAMDOD001 v6) n'était pas modélisée.
- **9 composants en avance → version réelle — `ca77d04`** : `rod002` → 202501, `rod004`/`rod006`/`rod110` → 202001, `rod149` → 201401, `guarantee2xx`/`3xx` → 202401, `guarantee5xx` → 202501, `guarantee6xx` → 201501. Ils annonçaient un millésime 202701 inexistant en amont.

Ces deux chantiers tranchent l'ambiguïté laissée par le README : **un composant partagé porte le millésime de sa propre version MCI**, pas celui de la release du registre dans laquelle il est livré.

### 1bis. Réalignement des 13 messages — `0550ac0`

`M0104Ann`/`Res`/`Sus`, `M0147`, `M0151`, `M0203`, `M0204`, `M0214`, `M0304`, `M0308`, `M9101`, `M9103`, `M9120` passent en **202701**, avec le x944 issu de `MCIsTitle.Version` (9, 9, 8, 7, 3, 10, 16, 8, 16, 6, 3, 10, 5).

Recalage d'estampille, vérifié et non supposé : le diff `MCILines` entre version courante et version cible donne trois deltas, tous déjà reflétés dans le registre — le renommage du libellé ATT+A055 sur les trois M0104 (appliqué en `1f0ad04`), le retrait de « Qualité adresse eMail » de M0203 et M0214 (jamais modélisé ici), et l'ajout de « Message content inventory identifier » à M9101 (présent depuis `e37e0e9` sous `exchangeUnitBusinessContentDescription`). Les sept autres ont un delta nul.

Chaque bump déplace cinq artefacts — schéma, deux payloads, rapport de validation — plus les entrées de `compatibility.json` et `schemaRouter.json`. Le numéro de version vit en **quatre endroits** par message : le `const` du schéma lui-même, les payloads, la liste `anyOf` du routeur et son dispatch `if/then` ; les quatre doivent bouger ensemble sous peine de rompre le routage. Contrôle ajouté : les 53 entrées du routeur concordent avec `compatibility.json` sur le x944 et le chemin de schéma.

**Écart pré-existant laissé en l'état** : `ECLAFILN` est routé mais absent de `compatibility.json`.

### 2. Corrections de listes issues du balayage 2026

Un balayage systématique de tout ce qui porte une date 2026 dans la DB (`VALEUR`, `VALEURTELEBIB`, `A_DE`, `A_DE_QUALIFIANT`, `CODETELEBIB`) a révélé des changements absents des trois pages `TempText2027` — les pages ne couvrent pas les modifications faites en 2026 sur la release 2026.

- **`claimType_V7` → `V8` (A1D2) — `be330f7`** : ajout de `revenueInsurance` (code 290, `Datcre` 2026-04-30). Aucun retrait.
- **`guaranteeType_V1` → `V4` (A574) — `da22d24`** : le registre livrait une V1 à 205 valeurs contre une V4 à 202 en DB, avec une soixantaine d'écarts de nommage. Fichier **régénéré** depuis la DB plutôt que rapiécé. Neuf valeurs devaient aussi être renommées dans des `enum`/`const` codés en dur qui ne passaient pas par le `$ref` de liste (`guarantee`, `subGuarantee`, `perRodIcdGen`, `perRodIsdGen`, `M0140`) — correspondances validées par comparaison des libellés français. Adopter les noms DB importe leurs verrues (`allIn_transports_`, `clFamily_kb_`, `additionalGuanrantees_fire_` avec sa faute, `litte`/`litti`) : c'est la « catégorie C » que l'audit de juillet avait laissée au groupe de travail, appliquée ici sur décision explicite.
- **`legalFormCode_V15` (A130) — `3baaa3b`** : 11 clés réalignées. Dix avaient perdu leur suffixe de code — même défaut que `4aa0f3b`, que cette liste avait échappé. La onzième est le changement 2026 : `privateCompany` → `privateLimitedCompany` (A130 code A1, 2026-06-12). Renommage en place plutôt que régénération : le diff de fond donne 11 renommages, **zéro libellé modifié** et un ordre inchangé.

### 3. Vérifiés, rien à faire

- **`fuelCode_V8` (5015)** : `dieselAndHydrogen` (2026-02-19) déjà présent, et la DB ne crée pas de V9 — mise à jour en place déjà intégrée.
- **`P11S` / `P11T` / `P11U`** : ces trois éléments franchise sont **retirés** au 2026-01-01, pas manquants. Ils n'apparaissent que dans `DEDxxx` v1 à v6 et sont absents de la v7 (202701) courante. Notre `deductible.202701.json` porte 26 propriétés face aux 26 lignes de `DEDxxx` v7 — alignement 1:1, le retrait est déjà reflété.
- **`IBP7`** : non modélisée, aucun MCI ne l'utilise.

### Reste à faire

- **Écart pré-existant** : `ECLAFILN` est routé par `schemaRouter.json` mais absent de `compatibility.json`.
- **À signaler à Telebib** : M0131 manquant dans la liste ATT+A055 du MCI ; code CMPB 83 absent des pages TempText.

## [Published] — 2026-08-17 — Changements 2026 (release 2027)

Intégration des changements datés 2026 annoncés sur les pages `TempText2027` (contrats · sinistres · comptable). Les pages sinistres et comptable n'ajoutent aucun changement 2026 par rapport à la page contrats. La DB `tb2` fait oracle : versions de listes (`VALEURTELEBIB.Version`), obsolescences (`VALEUR.Datdel`), longueurs (`A_DE.Lgr`), cardinalités (structures MIG) et noms JSON (table `c66e3_telebib_edi2json`). Les 108 payloads sont revalidés contre la chaîne complète (422 schémas, racine `messageEnvelope`, draft 2020-12) après chaque chantier : 108/108 verts.

### 1. Listes de codes — 4 bumps de version

- **`countryCode_V4` → `V5` (519B) — `84a8ef4`** : retrait des 5 codes rendus obsolètes au 01/01/2027 (`AN`, `CS`, `RCA`, `SUD`, `TP`). Retrait aussi de **`YU`** (Yougoslavie), résidu que le registre traînait alors que la DB l'avait supprimé en **2011** — c'est ce qui expliquait 257 codes côté registre contre 256 en DB pour la V4. Enum finale identique à la DB valeur par valeur (251 codes). Consommateurs repointés : `address`, `licence`, `M0123`.
- **`nationality_V11` → `V12` (A121) — `fd68f63`** : retrait des 4 nationalités correspondantes (`ofSerbiaAndMontenegro`, `centralAfricanesian`, `sudanese_SUD`, `ofTimorLeste_TP`). A121 n'a pas d'entrée pour `AN`. Enum identique à la DB (251 valeurs), `x-enum-labels` synchrone. 14 consommateurs repointés.
- **`motherTongueLanguage_V2` → `V3` (A10T) — `83e5302`** : ajout de `romanian` (code 23). Seul changement de liste que la source annonce explicitement comme créant une nouvelle version. Nom `motherTongueLanguage` conservé malgré le `LblTech` DB `LanguageCodeOfThePartyConcerned` (un renommage casserait les payloads sans gain fonctionnel).
- **`mpbCodeInsurerOrigin_V16` → `V17` (CMPB) — `152605e`** : **3** valeurs ajoutées, pas 2. Outre `84`/`85` (préférence digitale appliquée / non appliquée, 31/07/2026), la DB porte **`83`** `sentConfirmationOfCashbackReimbursementToTheCustomer` (`Datcre` 2026-04-16), absent des trois pages TempText — celles-ci ne sont donc pas exhaustives pour 2026.

Le registre ne gardant qu'une version par liste, les anciennes versions sont remplacées et non conservées en parallèle. Aucun payload ni rapport de validation ne référençait une valeur retirée.

### 2. Segment ADR — `5e18c9b`

`houseNumber` 5 → 11 et `boxNumber` 4 → 10 positions alphanumériques (confirmé par `A_DE` : X003 `Lgr=11`, X004 `Lgr=10`, `Datmod` 2026-07-31). **Un seul fichier** : l'adresse étant centralisée dans `address.202701.json`, les 48 messages listés comme impactés y accèdent par `$ref`. Relâchement de `maxLength`, donc strictement permissif.

### 3. Objets de risque

- **`rod090` (animal) — `a0beece`** : ajout de `dateOfBirth` (DTM+001), `isAnimalVaccinated` (BIN+7001), `isAnimalMicrochipped` (BIN+7002) et `animalBreed` (FTX+075, `maxLength` 350 = C020 × 5 × X020(70)). Tous optionnels, dans l'ordre DB. La source mentionne aussi d'étendre la définition de **FTX+061** au numéro de puce : référence erronée — FTX+061 résout vers `groupingFileUrl` et est absent de ROD090 ; le numéro matricule est **RFF+061** → `registrationNumber`, dont la description couvrait déjà le numéro de puce.
- **`rod001` (véhicule) — `8e6c226` + `CORRIGE`** : ajout de `engineCapacityInCC` (QTY+003) au niveau véhicule, dans l'ordre DB. Les deux autres points de la même entrée sont appliqués également : `propulsionUnit` devient `propulsionUnits`, array `minItems: 1` et **obligatoire** (`MCILines` ROD001 v19, Seq 1470 « Moteur » : `Mandatory=1`, `1..n presencies`), et l'obligation conditionnelle puissance-ou-cylindrée est posée en `anyOf` (Seq 570 « Mandatory when QTY+003 absent », Seq 595 « Mandatory when QTY+004 absent »). Le commit `8e6c226` avait écarté ces deux points en concluant à tort que la DB contredisait la source : les multiplicités de groupe et les conditions ne sont pas portées par la structure de segments mais par `MCILines`, table qui n'avait pas été consultée. 8 payloads (4 MIG × min/full) complétés en conséquence.

### 4. Libellé ATT+A055 — `1f0ad04`

« Etat de l'acceptation de la nouvelle affaire ou du projet » → « Etat de l'acceptation », dans les 3 langues, sur les 16 schémas portant `acceptanceStatus`. Deux écarts avec la liste officielle des messages impactés : **M0131 inclus** bien qu'absent de la liste (la DB confirme qu'il porte ATT+A055, la liste source est donc incomplète), et **M0122 laissé tel quel** bien que listé (sa formulation était déjà générique).

### 5. Format d'émission de l'unité d'échange — `869d384`

X940 : nouvelle valeur `JS` pour la norme JSON, `J1` renommé JSON → JSIfact (`A_DE_QUALIFIANT` : `Json_JS` créé le 2026-08-11, `Jsifact_J1` modifié le même jour). `messageDataBlock.exchangeUnitIssuingFormat` passe de `const "j1JSONFormatWithValidJSONContent"` à `const "json"`, et les **108 payloads** suivent. Gardé en `const` plutôt qu'en `enum` acceptant les deux : ce registre ne produit pas de JSIfact. X940 reste modélisé en `const` et non en liste de codes (absent de la table de mapping et de `CODETELEBIB`, version de liste de qualifiants inchangée à 1).

### 6. M0124 — GIS+A09J — `01d9468`

Ajout de `updatePolicyHolderDigitalPreference`, modélisé en `processingIndicator` restreint à une valeur booléenne — forme conforme à la DB (X021 / C025 / X022 plus X901 / X902 optionnels, `changed_to_boolean = Y`), soit le patron déjà utilisé dans ce fichier pour GIS+A058, et non le booléen nu réservé aux GIS sans X901 (ex. GIS+510Z). Payload `_full` étendu pour tenir la convention de couverture exhaustive des propriétés de premier niveau (37/37).

### Reste à faire

- **Alignement de versions** : 13 messages et 10 composants partagés sont en retard sur leur version EDIFACT 2027 (M0104Ann/Res/Sus, M0147, M0151, M0203, M0204, M0214, M0304, M0308, M9101, M9103, M9120 ; dptDam001/Gen, dptDamDod001/030/Gen, evtRod001/01x/Gen, perRod01x, perRodGen). Bloqué sur la convention d'estampillage des composants partagés : 9 composants portent `202701` alors que leur version EDIFACT est antérieure (`rod002`, `rod004`, `rod006`, `rod110`, `rod149`, `guarantee2xx`/`3xx`/`5xx`/`6xx`), ce qui suit le README (« versionnés par année de release ») mais contredit les 10 ci-dessus.
- **À signaler à Telebib** : FTX+061 vs RFF+061 dans ROD090 ; M0131 absent de la liste ATT+A055 ; le code CMPB 83 absent des pages TempText.

## [Published] — 2026-07-14 — Audit registre (mécanique · cardinalité · complétude)

Passe d'audit multi-couches avec la DB comme oracle (le validateur ne voit que payload⇄schéma, aveugle aux écarts de fidélité). Chaque correctif revalidé sur les 2 moteurs (Python + .NET).

### 1. Mécanique & références (couche 1)

- **`$id` canonique sur 5 listes officielles — `760605f`** : `adrClassesCode_V1`, `divVehicleTypeCode_V7`, `fuelCode_V8`, `specialNumberPlateCode_V4`, `vehicleCategoryCode_V2` avaient gardé un `$id` **relatif** (suite au `git mv` `e08c398`) → `$ref` des consommateurs (rod001, M0151, M0147, M0216) cassés + listes orphelines. Masqué en validation car les moteurs forcent le `$id` canonique au chargement.
- **Suppression de 2 `$defs` orphelins — `3df11ac`** : `EvCDonClaim/RepairInKindServiceProvider` (PTY+061 absent de la DB → résidu de template) et `M0701/MainPolicyHolder` (doublon ; preneur déjà porté par `currAccountLine.mainPolicyHolder`). Aucune propriété manquante après vérif DB.

### 2. Cardinalité DB ↔ array/scalaire (couche 3)

- **`clauseFullText` — `dc1ce72` + `c20d3ac`** : aligné sur l'occ réel de `FTX+053`, qui **varie par MIG**. Passé en `array<string(350)>` là où occ=n (M0101/M0109/M0114) ; laissé/remis en `string(350)` là où occ=1 (M0119/M0121/M0104Tft/M0104TftR). Balayage FTX exhaustif : aucun autre cas.
- **`fsmaRegisteredActivity` — `dc1ce72`** : `ATT+A46G` occ=3 → passé de scalaire à `array maxItems:3` (M0109).

### 3. Complétude & nommage (couche 4)

- **M9101 (description courtier) — `e37e0e9`** : champs datablock (`exchangeUnitBusinessContentDescription/Version`, `domain`) remontés en tête + ajout de `partyQualifier` (X071, obligatoire en DB, était **non modélisé**) en `const "correspondent"` ; partie conservée inlinée.
- **M9103 — `c0f4125`** : ajout de `partyQualifier` (X043) manquant, en `$ref` libre vers `partyQualifier_V1` (valeur non figée) et **optionnel** (PTY+xxx mand=False, contrairement à M9101).
- **`riskObject` → `riskObjects` — `0eaa4f5`** : array ROD (occ=n) nommé au singulier dans M0101/M0109/M0114, contre le pluriel du tag CSV (`ROD+00x → riskObjects`) et 23 autres messages. Pur renommage (cardinalité déjà correcte).
- **`covers` → `coverages` — `0b95f8a`** : garantie IDD alignée sur le tag CSV (`IDD+xxx → coverages`) dans les 3 briques `evtRod*`. `formula` (IFD) laissé au singulier car occ=1.

### 4. `domain` rendu obligatoire — `ac95aa8`

- `domain` (niveau dataBlock) était défini mais absent du `required` dans 9 M-messages (M9101/M9120/M9130/M9103/M0105/M0140/M0302/M0303/M0307) et EvCDonClaim. Toute la famille sinistre + 44/53 MIGs l'exigent ; les exceptions étaient d'anciens contract-intermediary/financiers sans justification. Généralisé (schémas + payloads `_min`).

### 5. Sortie d'EvCDonPre du registre — `75d2ba7`

- EvCDonPre était modélisé mais jamais câblé (pas de discriminant, absent de `schemaRouter`/`compatibility.json`, jamais `$ref`). Seul EvCDonClaim (discriminant ECLAFILN) a du sens parmi les échanges contextuels. Retrait schéma + payload + rapport de validation.

### 6. Cardinalité & nommage (suite tags CSV non consommés)

- **`deductible` → `deductibles` — `a1f8cb9`** : `DED` occ=n (répétable, ICDGen/ISDGen) → scalaire passé en array dans `guarantee`/`subGuarantee`. Laissé optionnel (garanties réelles sans franchise).
- **`settlement`/`valuation` → `settlements`/`valuations` — `d8d8afb`** : déjà des arrays (PAT/VAL occ=n) mais nommés au singulier → alignés sur le pluriel CSV (`dptDamGen`/`dptDamDodGen`).
- **2 fuites XML tag — `32ff5a7`** : `investmentsInLifeInsuranceWithPartiallyGuaranteedReturnAmount` → `investmentsInLifeWithPartiallyGuaranteedReturnAmount` (MOA+202, partyPhysicalPerson, 3 siblings déjà corrects) ; `riskObjectInstanceNameText` → `specificName` (FTX+069, riskObjectCommon). Détectées par la sonde inverse (tags CSV jamais consommés), invisibles à la sonde xml-leak (XML tag « nettoyé »).

### 7. Hygiène — codes EDI en descriptions — `de7f4e9` + `d4e0b85`

- Purge des références transport-layer (codes TAG+QUAL/DE) présentes dans les descriptions — 0 code EDI en description dans tout le registre.

### Note gouvernance (hors périmètre repo)

- **Catégorie C** (vocabulaire des discriminants `objectQualifier`/`lossQualifier` divergent du tag CSV, ex. `terrain` vs `landPlot`) : nécessite une réécriture des **valeurs de listes de codes** → soumis au groupe de travail, non appliqué unilatéralement. Idem valeurs `…Insurance…` dans `attributeQualifier_V1`/`monetaryAmountQualifier_V1`.

## [Published] — 2026-07-13 — Bloc Action (ACT) : forme conforme

### 1. Bloc ACT remodélisé `actions[]` / `actionQualifier` — `22b8f37`

- Le bloc Action était modélisé **à l'envers** : array externe `action` + array interne `actions[]`
  (double imbrication du même axe de répétition `ACT+00x`).
- DB : `ACT+00x` est le segment *trigger* d'un groupe `XRH/XRT` répétable ; `A_SEGMENT_LAYOUT` confirme
  qu'un ACT ne porte qu'un DE (`X077`, occ 1) → **un ACT = un seul code**, ses satellites
  (`GIS`→documentRecipient, `DTM`→dates, `ATT+CMPB`→mpb/msbCodeInsurerOrigin, `FTX`→communicationText,
  `PTY+018`→correspondent) sont **par-ACT** (même patron que le groupe permis `QRS+A19D`).
- Forme conforme, pilotée par la cardinalité DB de chaque MIG :
  array répétable (occ=n) → `actions` (pluriel = tag CSV de `ACT+00x`) ;
  objet unique (occ=1) → `action` (singulier) ;
  feuille code → `actionQualifier` scalaire (`$ref actionQualifier_V1`), cohérent avec `ActionRating.actionQualifier`.
- Empreinte réelle = **4 MIGs** : M0124 (n), M0125 (n), M0126 (1, objet conservé), M0207 (n, variante `msbCodeInsurerOrigin`).
- Validé 2 moteurs : 8/8 (full+min) verts ; test adverse confirmant le rejet de l'ancienne forme.

## [Published] — 2026-07-09 — Listes officielles : emplacement + forme conforme

### 1. 7 listes officielles déplacées `telebib/` → `official/` — `e08c398`

- Colonne « Official list=Y » de `consolidated_json.csv` : ces 7 listes n'étaient pas encore sous `official/`.
  Déplacées (`git mv`) + `$id` et `$ref` consommateurs alignés :
  `mortgageReferenceIndexCode_V1`, `riskLabelCode_V2`, `divCommercialPlateCategory_V1`, `jointCommitteeCode_V1`,
  `fsmaBranchCode_V1`, `localPoliceZoneCode_V1`, `rdrScaleCode_V1`. Copies staging `lists/temp/` laissées inchangées.

### 2. `naceCode` harmonisé en attribut libre — `6356c5a`

- Pas de consensus sur l'origine de la liste NACE (européenne, pas belge) → `naceCode` gardé en
  `attribute.202701` (`attributeValueCoded` string 250), pas en liste de codes. M0216 l'était déjà ;
  M0205/M0206/M0210/M0211 alignés (`string(17)` inline → `$ref` ; payload `"x"` → `{"attributeValueCoded":"x"}`).
- `naceBel2008Code` : liste morte (non modélisée en 202701) → aucune action.

### 3. 7 listes officielles réécrites en forme conforme (depuis la DB) — `3701f44`

- Alignées sur les autres officielles : `enum(camelCase)+x-enum-labels` → `type:string` +
  `oneOf[{const:"<code EDI>", title:"<EN>"}]`.
- Codes = `VALEUR.Valeur`, titres = `VALEUR.Lbl-4` (EN), filtre `Datdel IS NULL`. Version inchangée, FR/NL abandonnés.
  Cohérence DB ↔ `list-values-edifact-mapping.csv` : OK sur 544 codes.
- Payloads remappés camelCase → code EDI (piloté par schéma) : M0147 (`auto`→`CAR`), M0216 (`zoneNivellesGenappe`→`5267`).
- Validé 2 moteurs : 53/53.

## [Published] — 2026-07-08 — Harmonisation du modèle document + conformité de nommage

### 1. Modèle document (DOC/X015) — harmonisation complète (BREAKING) — `81c46f1`

- **`documentQualifier` (X015) rendu OBLIGATOIRE** dans `document.202701` (M=1 universel, 541/541 segments DOC) ;
  `$ref` vers la liste `documentQualifier_V1`.
- **`const documentQualifier` sur 51 sites typés** (Option A : partout où le type est fixe) + 3 composants
  licence (`driverLicence`→`driverLicense`, `aeronauticalLicence`→`aeornauticalLicence`, `nauticalLicence`).
  Mapping type→const dérivé du **XML tag** de `consolidated_json.csv`. Sites génériques (`documents` M9730) =
  liste complète.
- **105 valeurs `documentQualifier` injectées** dans 35 payloads (walker piloté par schéma).
- **3 sosies inline `policyPackage`** (M0101/M0109/M0114) convertis vers le canonique `DocumentGroupPolicy`
  (`allOf[document, {…}]`, `unevaluatedProperties:false`).
- **Rename `documentValueCoded` → `documentIdentifier`** (X065, fidélité DB) ; collision isolée corrigée sur
  M0118 (retrait d'un `documentIdentifier`-qualifiedValue + `documentName` redondants).
- Validé 2 moteurs : 53/53 messages verts.

### 2. Conformité de nommage — XML tag → JSON tag consolidated — `7f7084e`, `1abae08`

- **12 propriétés** portaient le XML tag décapitalisé (parfois pluralisé sur array 1..n) au lieu du JSON tag
  faisant autorité — invisible au validateur (compare payload⇄schéma seulement). Corrigées :
  `declarationFinancialBulletins`→`financialStatement`, `partyCreditors`→`creditor`,
  `responseConvictions`→`convictions`, `sas*Code/Processcode/Binary`→forme JSON tag,
  `party{Sending,Receiving}Company`→`{sending,receiving}Company`, etc.
- **3 booléens de licence** alignés sur `consolidated_json_2` : `hasOneOrMore{Driving,Aviation,Nautical}Licences`
  → `…LicenceCategories` (QRS+A19D/H/J).

### 3. Autorité de nommage — `consolidated_json_2` adopté

- `consolidated_json.csv` remplacé par la nouvelle version équipe (16 diffs analysés : 4 renommages JSON tag
  - 12 flags « list→boolean » effacés).
- **Vérifié en DB** que la catégorie « list→boolean » ne nécessite aucun changement : le choix
  boolean vs `processingIndicator` est **contextuel par MIG** (présence de X901/X902/X023) et les schémas le
  reflètent déjà correctement (ex. `isCancelledPremiumInvoiceToBeReturned` : boolean sur 3 MIGs sans X901,
  `processingIndicator` sur 2 MIGs avec X901).

## [Published] — 2026-07 (depuis `0163d42`)

Grands chantiers : RULE 131 (null interdit), payloads min/full + validation 2 moteurs,
corrections du modèle de transport, audit des `required` internes + invariant `{}`.

### 1. Conversions codées → booléen (Pattern B)

- `processingIndicator` accepte une valeur codée booléenne ; `isInfraAnnualTerminationApplicable`,
  `isCancelledPremiumInvoiceToBeReturned`, `knowledgeOf*`, `isDirectDebit` passés de liste à booléen.
- Fix `theVehicleIsOutOfServiceBinary` → `isVehicleImmobilised` ; M0304 : +10 propriétés racine Mandatory.

### 2. RULE 131 — `null` interdit (BREAKING, supersede RULE 105)

- Optionalité = omission du `required`, jamais `null`.
- `null` retiré de **toutes** les catégories + `messageEnvelope` + composants/primitives partagés ; exemples ADR nettoyés ; 6 payloads baseline corrigés.

### 3. Payloads `min`/`full` + dossier `validation/`

- Répertoire **`payloads/`** calqué sur `schemas/` : 2 payloads enveloppe/message — `_min +`_full`.
  **53 messages**, valides sur les 2 moteurs.
- **`validation/`** (calqué sur `schemas/`) : verdict des 2 moteurs (python jsonschema + dotnet
  JsonSchema.Net) par message ;

### 4. Corrections du modèle de transport

- **BREAKING** : `domain` déplacé du dataBlock vers le **contenu** du message (const par-MIG où fixé,
  sinon `$ref` libre) ; rendu requis par-MIG (44/53).
- **BREAKING** : renommage `referenceNumber` → **`referenceContent`** (X051) — composant `reference` + 52 payloads + mapping.

### 5. Audit des `required` internes + invariant `{}`

- Cause : RULE 106 vide le `required` des composants partagés → champs Mandatory internes non enforced
  (`policyReference: {}` validait à tort).
- Alignement de l'arbre DB (mandatory par-MIG, groupes XRH/XRT,
  composites, résolution `allOf`, feuilles via `allOf`) aux schémas et ajoute les `required` manquants,
  scopés par instance. Appliqué aux 5 catégories (referenceContent, adresses, propriétés racine —
  ex. M0308 6→16 —, items evtRodGen/dptDamGen).
- **Composites-valeur intrinsèques** : `required` du champ-valeur dans `processingIndicator`,
  `attribute`, `indexedAmount`, `reference` (un composite présent porte sa valeur).
- **Parties** : `partyCommon.required` depuis les briques DB PP/PM/GRP ; type-spécifiques (PP→firstName,
  PM→kboBceNumber) dans les branches `if/then` de `party.202701.json` ; `partyIdentification` au point
  d'appel. Review polymorphisme (`Main.Includes`) → M0701 intermediary/insurer corrigés.

### 6. Échanges contextuels (nouvelle catégorie `schemas/contextual-exchange/`, EN COURS)

- Transport partagé (messageEnvelope + schemaRouter), contenu séparé. Seul **EvCDonClaim** a un
  discriminant (X943=`ECLAFILN`) → routé, payload enveloppé ; les autres = schémas standalone.
- **EvCDonPre** (preneur) : partie **inline** dans des `$defs` (jamais la party polymorphe), attribut
  `partyQualifier` (preneur/copreneur). `partyCommon` intouché.
- Reste : EvCROD*, EvCDonInterm, EvCDonDoc, ConContract, Quittance, génériques.

### 7. Audit complet des valeurs codées

- **Bug `typeOfDocumentSentToInsurer`** (GIS+C390) : string libre → `$ref` direct (vérif DB : C025 ne contient que X022, donc pas de wrapper processingIndicator). 8 schémas claim alignés.
- **Audit systémique** (croisement schémas ↔ `consolidated_json.csv` ↔ DB VALEUR/Segment) :
  - *Issue 1* — 12 propriétés en string libre alors qu'une liste existe (`movementCode`, `billingRecipient`, `recipientOfInsuranceCertificate`, 9× `investmentsIn*`) → `$ref`. Listes réactivées depuis `backup/unused_lists/` (orphelines à cause du bug).
  - *Issue 2* — valeurs codées simples sur-emballées dans `attribute`/`processingIndicator` (`coInsuranceCompanyType`, 12 attributs M0147, `communicationLanguage`, `brbOperation`, `recipientOfTheDocument`…) → `$ref` direct. Wrapper conservé seulement si le MIG a le détail (X901/X902/X012).
  - 50 propriétés réécrites, 202 valeurs payload, 53/53 messages valides 2 moteurs.

---

## [Published] — 2026-06-18

Value-list registry cleanup and alignment, plus naming-convention harmonization.
Branch `master` (local, not pushed).

### Removed

- **34 unreferenced value lists** moved out of the registry into
  `backup/unused_lists/` — registry goes from **309 to 275 lists**. (`aa3e6fe`)
  - Method: transitive `$ref` closure from the 53 messages + the envelope; a list
    reached by no `$ref` is considered unused. 0 broken references.
  - Intentionally kept: the **7 "envelope" lists** (transport layer) referenced by
    `messageEnvelope` / `messageDataBlock` — `senderTypeCoded`, `recipientTypeCoded`,
    `groupType`, `exchangeUnitActionCoded`, `exchangeUnitType`, `applicationReturnCode`,
    `domainCode`.
  - Breakdown of the 34: **8 superseded** (same EDI code as a still-used list —
    e.g. `clienteleType_V2`/`policyPackageType_V2`/`ratingType_V2`, plus the X912
    collision artifacts `claimAssessorAppointment`, `claimMessageDiscover`, `rdrEpl…`,
    `requestAdjustment…`, `requestNoClaims…`) + **26 orphaned** (9 `investmentsIn*`,
    6 "qualifier" lists X013/X015/X016/X047/X050/X071, 11 others).

### Fixed

- **ACT segment naming** harmonized across schemas, list, config and payloads.
  (`3e39d72`)
  - Convention: ACT sub-group head → `$def` = XMLTag, property = lcfirst(`$def`).
  - `M0214` (ACT+998, concrete): `managementAct`/`ActionManagementAct` →
    **`actionGeneric`/`ActionGeneric`** (fixes a label wrongly taken from ACT+001).
  - `M0125`, `M0207` (ACT+xxx/00x, wildcard): `managementAct`/`ActionManagementAct` →
    **`action`/`Action`** (consistent with `M0124`/`M0126`).
  - List `actionQualifier_V1.json`: enum value `action` → **`actionGeneric`**.
  - Naming sources `config/consolidated_json.csv` and `config/tagnames_conversion.csv`:
    `ACT+998` → `actionGeneric` (keeps regeneration stable).
  - 3 test payloads updated.
- **12 value lists realigned with the database** (`VALEUR` / `A_DE_QUALIFIANT` as the
  source of truth). (`a441034`)
  - `rdrScaleCode_V1.json` (ATT+CP86): restored the **4 distinct `oppDirection_*`
    values** (codes 20/21/23/24, previously collapsed into a single `oppDirection`)
    and untruncated code 33 (`priorityObligationXHadPriority` →
    `priorityObligationXHadPriority_YSightHindered`). 18 distinct values + FR/NL labels.
  - `circumstancesOfAccident_V5`, `claimType_V7`, `codeListIdentifier_V1`, `fleetType_V1`,
    `jointCommitteeCode_V1`, `legalFormCode_V15`, `movementDueToPerequation_V1`,
    `policyType_V11`, `repaymentType_V2`, `sourceOfFunds_V2`, `vehicleCategoryCode_V2`:
    missing / renamed values reconciled with the DB.

### Changed

- **Inline party `$defs`**: dropped the `Party` prefix in favor of the bare role form
  (property = lcfirst(`$def`)), aligned with the majority convention (36 files).
  20 message schemas updated. (`4f7a63b`)
  - `PartyInsurer`→`Insurer`, `PartyIntermediary`→`Intermediary`,
    `PartyMainPolicyHolder`→`MainPolicyHolder`, `PartyClaimsHandler`→`ClaimsHandler`,
    `PartyProviderRepairInKind`→`RepairInKindServiceProvider`.

### Added

- **`list-values-edifact-mapping.csv`**: per-value mapping of the 275 active lists —
  `list_file, edi_code, xml_name, json_value, xml_value, edi_value, status,
  used_in_message`. 4748 rows; every value resolved to its EDIFACT code except
  `segmentationCriterion` (ATT+A535 — free string, no value list in the DB). (`5764edb`)

### Notes

- `segmentationCriterion_V1.json` (ATT+A535) has no value list: it is a free string on
  the DB side (expected behavior, not a defect).
- Two name sources coexist in the DB for the same qualifier code: `A_DE_QUALIFIANT`
  (data element X*) and `EDI2XML` SegmentQualified (segment + qualifier). Example:
  `ACT+998` = `ActionGeneric` (segment) vs X077+998 = `Action` (data element). The value
  `actionGeneric` follows the segment-qualified form.
