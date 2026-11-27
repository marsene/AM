
# Projet Python : traitement des données et jointure
### Arsene Marq

## Phase 1 : recherche des données

J’ai consulté Eurostat, car je savais que cette plateforme proposait des données sur de nombreux sujets. J’ai choisi de travailler sur la part de la population âgée de 20 à 64 ans en Europe en 2026.

## Phase 2 : objectif de mon rendu

Je voulais connaître cette proportion par pays, et non par région. Les données étant nombreuses, je souhaitais les simplifier afin d’en faciliter la lecture.

## Phase 3 : réalisation

Le script suit trois étapes : 
* 1) il copie, sans modifier `age.xlsx`, les huit premières lignes de la feuille « Sheet 1 » dans la feuille « metadata ».
* 2) Il traite ensuite la colonne `NUTS_ID` en Python afin d’éviter les erreurs d’affichage, puis calcule les moyennes des pourcentages par pays à partir des codes NUTS.
* 3) Le classeur généré contient les feuilles « metadata », « Metadonnees », « Donnees 2026 » et « Moyenne par pays », dans cet ordre.

## Phase 4 : le code

from collections import defaultdict
from math import isclose
from pathlib import Path
from statistics import mean

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent


def to_number(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.strip().replace(",", "."))
        except ValueError:
            return None
    return None


def format_table(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column in ws.columns:
        width = max(len(str(cell.value or "")) for cell in column) + 2
        ws.column_dimensions[get_column_letter(column[0].column)].width = min(
            max(width, 12), 55
        )


def main():
    age_wb = load_workbook(ROOT / "age.xlsx", data_only=True)
    age_ws = age_wb["Sheet 1"]
    header_row = next(
        (
            row_number
            for row_number, row in enumerate(
                age_ws.iter_rows(min_row=1, max_row=15, values_only=True), 1
            )
            if tuple(
                str(value).strip() if value is not None else ""
                for value in row[:4]
            )
            == ("NUTS_ID", "NOM", "NOM_LATIN", "POUCENTAGE")
        ),
        None,
    )
    if header_row is None:
        raise ValueError("En-tetes NUTS_ID, NOM, NOM_LATIN et POUCENTAGE introuvables.")

    text_path = ROOT / "texte.xlsx"
    has_reference_data = text_path.is_file()
    wb = Workbook()
    wb.remove(wb.active)

    # Etape 1 : copier les metadonnees avant tout traitement des donnees.
    metadata = wb.create_sheet("metadata")
    for row in age_ws.iter_rows(min_row=1, max_row=8, values_only=True):
        metadata.append(row)

    metadata_info = wb.create_sheet("Metadonnees")
    for row in [
        ("Indicateur", "Dependance des personnes agees (OLDDEP3)"),
        ("Annee", 2024),
        ("Unite", "Pourcentage"),
        ("Source", "Eurostat - demo_r_pjanind3"),
        (
            "Fichiers",
            "age.xlsx et texte.xlsx" if has_reference_data else "age.xlsx uniquement",
        ),
        ("Jointure", "Code de region NUTS"),
        (
            "Moyenne",
            "Moyenne simple des valeurs numeriques au niveau geographique "
            "le plus detaille disponible dans chaque pays.",
        ),
        ("Valeurs manquantes", "Exclues des moyennes."),
    ]:
        metadata_info.append(row)
    metadata_info.column_dimensions["A"].width = 24
    metadata_info.column_dimensions["B"].width = 100

    # Etape 2 : preparer les codes NUTS et verifier les correspondances.
    age_regions = {}
    for row in age_ws.iter_rows(min_row=header_row + 1, values_only=True):
        _, code, name, value = row[:4]
        if code:
            age_regions[str(code).strip()] = (name, to_number(value))

    regions = {}
    countries = {}
    if has_reference_data:
        data_ws = load_workbook(text_path, data_only=True)["Sheet 1"]
        for row in data_ws.iter_rows(min_row=11, values_only=True):
            code, name, value = row[:3]
            if not code:
                continue
            code = str(code).strip()
            if code in regions:
                raise ValueError(f"Code geographique en double : {code}")
            regions[code] = (name, to_number(value))
            if len(code) == 2:
                countries[code] = name
    else:
        regions = age_regions.copy()
        countries = {
            code: name
            for code, (name, _) in age_regions.items()
            if len(code) == 2 and name
        }
        if "BE" not in countries:
            countries["BE"] = "Belgique"

    if not age_regions:
        raise ValueError("Aucune region exploitable dans age.xlsx.")

    if has_reference_data:
        missing = sorted(age_regions.keys() - regions.keys())
        if missing:
            raise ValueError(
                f"{len(missing)} code(s) absent(s) de texte.xlsx : "
                f"{', '.join(missing[:5])}"
            )

        for code, (_, age_value) in age_regions.items():
            data_value = regions[code][1]
            if (age_value is None) != (data_value is None) or (
                age_value is not None
                and not isclose(age_value, data_value, rel_tol=0, abs_tol=1e-9)
            ):
                raise ValueError(f"Valeurs differentes entre les fichiers pour {code}")

    joined = wb.create_sheet("Donnees 2024")
    joined.append(
        [
            "Code pays",
            "Pays",
            "Code region",
            "Region",
            "Valeur 2024 (%)",
            "Moyenne pays 2024 (%)",
        ]
    )

    # Etape 3 : calculer la moyenne des regions les plus detaillees par pays.
    deepest_level = defaultdict(int)
    for code in regions:
        country = code[:2]
        if country in countries:
            deepest_level[country] = max(deepest_level[country], len(code))

    values_by_country = defaultdict(list)
    for code, (_, value) in regions.items():
        country = code[:2]
        if (
            country in countries
            and len(code) == deepest_level[country]
            and value is not None
        ):
            values_by_country[country].append(value)

    averages = {
        country: mean(values) for country, values in values_by_country.items()
    }

    for code, (age_name, _) in sorted(age_regions.items()):
        country = code[:2]
        if country not in countries:
            raise ValueError(f"Nom de pays introuvable pour {code}")
        name, value = regions[code]
        joined.append(
            [
                country,
                countries[country],
                code,
                name or age_name,
                value,
                averages.get(country),
            ]
        )

    summary = wb.create_sheet("Moyenne par pays")
    summary.append(["Code pays", "Pays", "Moyenne 2024 (%)", "Regions utilisees"])
    for country, average in sorted(averages.items()):
        summary.append(
            [country, countries[country], average, len(values_by_country[country])]
        )

    for ws in (joined, summary):
        format_table(ws)

    for row in joined.iter_rows(min_row=2):
        row[4].number_format = row[5].number_format = "0.00"
    for row in summary.iter_rows(min_row=2):
        row[2].number_format = "0.00"

    output = ROOT / "donnees_2024_jointes.xlsx"
    wb.save(output)
    print(f"Fichier cree : {output}")
    print(f"Regions jointes : {joined.max_row - 1}")
    print(f"Pays avec moyenne : {len(averages)}")


if __name__ == "__main__":
    main()

## Phase 5 : analyse

On remarque qu’en France, au Portugal, en Bulgarie et en Finlande, la moyenne de la part de la population âgée de 20 à 64 ans se situe entre 44 % et 49 %. Ces moyennes sont donc relativement proches.

À l’inverse, en Turquie, au Luxembourg, en Islande et en Irlande, les pourcentages vont de 19,54 % en Turquie à 27,50 % en Irlande. Cet écart peut s’expliquer par le nombre limité de régions prises en compte. Les résultats se situent davantage aux extrêmes et peuvent refléter une population majoritairement jeune ou, au contraire, majoritairement âgée, voire une combinaison des deux.

## Phase 6 : conclusion

Les données obtenues grâce à ce traitement nous permettent d’analyser, pour 2026, la part de la population âgée de 20 à 64 ans dans chaque pays. Cette information peut être utile pour étudier plusieurs sujets, notamment l’évolution démographique de l’Europe. Elle peut également donner une idée du nombre de personnes en âge de travailler dans chaque pays. Même si ce tableau ne tient pas compte des taux de chômage, il permet d’estimer cette population. Enfin, ces données servent à étudier la répartition des âges et à déterminer si la population d’un pays est homogène ou dispersée.