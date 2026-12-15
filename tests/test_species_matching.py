from types import SimpleNamespace

import pandas as pd
import pytest
from openpyxl import load_workbook

from species_matching import match_names, translate


def settings(**overrides):
    values = {
        "master_sci_name": "ScientificName",
        "master_com_name": "CommonNameBA",
        "master_taxon_id": "SpeciesID",
        "master_family_name": "FamilyScientificName",
        "source_sci_name": "scientific_name",
        "source_com_name": "common_name",
        "source_family_name": "family_name",
        "source_alt_sci_name": "scientific_nme_synonym",
        "source_alt_com_name": "common_nme_synonym",
    }
    values.update(overrides)
    return SimpleNamespace(**values)


def master_frame():
    return pd.DataFrame(
        {
            "ScientificName": ["Anas example", "Cygnus sample"],
            "CommonNameBA": ["Example Duck", "Sample Swan"],
            "SpeciesID": [101, 202],
            "FamilyScientificName": ["Anatidae", "Anatidae"],
        }
    )


def source_frame(rows):
    return pd.DataFrame(
        rows,
        columns=[
            "scientific_name",
            "common_name",
            "scientific_nme_synonym",
            "common_nme_synonym",
            "family_name",
            "site",
        ],
    )


def dictionary_frame(rows):
    return pd.DataFrame(
        rows,
        columns=[
            "source_name",
            "name_type",
            "master_taxon_id",
            "master_sci_name",
            "master_com_name",
            "master_family_name",
            "status",
        ],
    )


def test_exact_scientific_match_returns_four_master_columns():
    source = source_frame(
        [
            ("Anas example", "Duck", None, None, "Anatidae", "A"),
            ("Anas example", "Duck", None, None, "Anatidae", "B"),
        ]
    )
    dictionary = dictionary_frame(
        [
            (
                "Anas example",
                "scientific",
                101,
                "Anas example",
                "Example Duck",
                "Anatidae",
                "exact_match",
            )
        ]
    )

    result = match_names(master_frame(), source, settings(), dictionary)

    assert result["master_taxon_id"].tolist() == [101, 101]
    assert result["master_sci_name"].tolist() == ["Anas example", "Anas example"]
    assert result["master_com_name"].tolist() == ["Example Duck", "Example Duck"]
    assert result["master_family_name"].tolist() == ["Anatidae", "Anatidae"]


def test_approved_translation_uses_dictionary_master_values():
    source = source_frame([("Old Anas name", "Duck", None, None, "Anatidae", "A")])
    dictionary = dictionary_frame(
        [
            (
                "Old Anas name",
                "scientific",
                101,
                "Anas example",
                "Example Duck",
                "Anatidae",
                "approved",
            )
        ]
    )

    result = match_names(master_frame(), source, settings(), dictionary)

    assert result.loc[0, "master_taxon_id"] == 101
    assert result.loc[0, "master_sci_name"] == "Anas example"
    assert result.loc[0, "master_com_name"] == "Example Duck"


def test_unapproved_translation_is_not_applied():
    source = source_frame([("Old Anas name", "Duck", None, None, "Anatidae", "A")])
    dictionary = dictionary_frame(
        [
            (
                "Old Anas name",
                "scientific",
                101,
                "Anas example",
                "Example Duck",
                "Anatidae",
                "unapproved",
            )
        ]
    )

    result = match_names(master_frame(), source, settings(), dictionary)

    assert result.loc[0, "master_taxon_id"] is pd.NA or pd.isna(result.loc[0, "master_taxon_id"])


def test_rejected_source_name_is_not_mapped():
    source = source_frame([("Out of scope bird", "Local name", None, None, "Other", "A")])
    dictionary = dictionary_frame(
        [("Out of scope bird", "scientific", pd.NA, pd.NA, pd.NA, pd.NA, "reject")]
    )

    result = match_names(master_frame(), source, settings(), dictionary)

    assert pd.isna(result.loc[0, "master_taxon_id"])


def test_invalid_translation_status_is_rejected():
    dictionary = dictionary_frame(
        [("Old Anas name", "scientific", 101, "Anas example", "Example Duck", "Anatidae", "maybe")]
    )

    with pytest.raises(ValueError, match="Invalid translation status"):
        match_names(
            master_frame(),
            source_frame([("Old Anas name", None, None, None, None, "A")]),
            settings(),
            dictionary,
        )


def test_run_populates_exact_and_unapproved_dictionary_rows(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    matched_path = tmp_path / "source_translated.csv"
    master_frame().to_excel(master_path, index=False)
    source_data = source_frame(
        [
            ("New source spelling", "New local name", None, None, "Anatidae", "A"),
            ("New source spelling", "New local name", None, None, "Anatidae", "B"),
            ("Anas example", "Example Duck", None, None, "Anatidae", "C"),
        ]
    )
    source_data.to_excel(source_path, index=False)
    run_settings = settings(
        master=str(master_path),
        master_sheet="Sheet1",
        source=str(source_path),
        source_sheet="Sheet1",
        translation_dictionary=str(dictionary_path),
        matched_output=str(matched_path),
    )

    translate(run_settings)
    translations = pd.read_excel(dictionary_path, sheet_name="translations")
    exact = translations.loc[translations["source_name"] == "Anas example"].iloc[0]
    pending = translations.loc[translations["source_name"] == "New source spelling"].iloc[0]
    matched = pd.read_csv(matched_path)

    assert exact["status"] == "exact_match"
    assert exact["master_taxon_id"] == 101
    assert exact["master_sci_name"] == "Anas example"
    assert exact["master_com_name"] == "Example Duck"
    assert pending["status"] == "unapproved"
    assert pd.isna(pending["master_taxon_id"])
    assert pending["source_fields"] == "scientific_name"
    assert pending["occurrences_in_latest_source"] == 2
    assert len(matched) == 3
    assert matched.loc[2, "master_taxon_id"] == 101
    assert matched.columns[-4:].tolist() == [
        "master_taxon_id",
        "master_sci_name",
        "master_com_name",
        "master_family_name",
    ]
    assert not {
        "candidate_taxon_ids",
        "candidate_scientific_names",
        "candidate_common_names",
    }.intersection(translations.columns)
    assert pd.ExcelFile(dictionary_path).sheet_names == ["translations", "master"]
    assert "master_taxon_id" not in pd.read_excel(source_path).columns


def test_repeated_name_keeps_all_distinct_source_examples(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            ("New source spelling", "Local name one", None, None, "Anatidae", "A"),
            ("New source spelling", "Local name two", None, None, "Anatidae", "B"),
        ]
    ).to_excel(source_path, index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )

    translations = pd.read_excel(dictionary_path, sheet_name="translations")
    name = translations.loc[translations["source_name"] == "New source spelling"].iloc[0]

    assert name["occurrences_in_latest_source"] == 2
    examples = name["source_examples"].split("; ")
    assert any("common_name=Local name one" in example for example in examples)
    assert any("common_name=Local name two" in example for example in examples)


def test_translation_workbook_master_reference_is_replaced_with_current_master(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master = master_frame().assign(OrderName=["Anseriformes", "Anseriformes"])
    master.to_excel(master_path, index=False)
    source_frame([("Anas example", "Example Duck", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    run_settings = settings(
        master=str(master_path),
        master_sheet="Sheet1",
        source=str(source_path),
        source_sheet="Sheet1",
        translation_dictionary=str(dictionary_path),
    )

    translate(run_settings)
    first_reference = pd.read_excel(dictionary_path, sheet_name="master")
    expected_reference = master[
        [
            "SpeciesID",
            "ScientificName",
            "CommonNameBA",
            "FamilyScientificName",
            "OrderName",
        ]
    ]
    assert first_reference.equals(expected_reference)
    assert pd.ExcelFile(dictionary_path).sheet_names == ["translations", "master"]

    changed_master = master.assign(CommonNameBA=["Renamed Duck", "Sample Swan"])
    changed_master.to_excel(master_path, index=False)
    translate(run_settings)
    refreshed_reference = pd.read_excel(dictionary_path, sheet_name="master")
    expected_refreshed_reference = expected_reference.assign(
        CommonNameBA=changed_master["CommonNameBA"]
    )

    assert refreshed_reference.equals(expected_refreshed_reference)
    assert refreshed_reference.columns.tolist() == [
        "SpeciesID",
        "ScientificName",
        "CommonNameBA",
        "FamilyScientificName",
        "OrderName",
    ]


def test_translation_workbook_adds_master_and_status_list_validations(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Unmatched bird", "Local name", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    workbook = load_workbook(dictionary_path)
    worksheet = workbook["translations"]
    validations = {
        str(validation.sqref): validation
        for validation in worksheet.data_validations.dataValidation
    }

    status_validation = validations["G2:G1048576"]
    assert status_validation.type == "list"
    assert status_validation.formula1 == '"approved,exact_match,reject,unapproved"'
    expected_validation_names = {
        "C2:C1048576": ("MasterTaxonIDValues", "'master'!$A$2:$A$3"),
        "D2:D1048576": ("MasterScientificNameValues", "'master'!$B$2:$B$3"),
        "E2:E1048576": ("MasterCommonNameValues", "'master'!$C$2:$C$3"),
        "F2:F1048576": ("MasterFamilyNameValues", "'master'!$D$2:$D$3"),
    }
    for cell_range, (defined_name, reference) in expected_validation_names.items():
        validation = validations[cell_range]
        assert validation.type == "list"
        assert validation.formula1 == f"={defined_name}"
        assert workbook.defined_names[defined_name].attr_text == reference
        assert validation.allow_blank


def test_run_seeds_unique_master_names_and_merges_source_provenance(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            ("Anas example", "Example Duck", None, None, "Anatidae", "A"),
            ("Unknown name", "Unknown common", None, None, "Anatidae", "B"),
        ]
    ).to_excel(source_path, index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")

    for name, name_type, master_column in [
        ("Anas example", "scientific", "ScientificName"),
        ("Example Duck", "common", "CommonNameBA"),
    ]:
        row = dictionary.loc[
            (dictionary["source_name"] == name) & (dictionary["name_type"] == name_type)
        ].iloc[0]
        assert row["status"] == "exact_match"
        assert row["master_taxon_id"] == 101
        assert row["master_sci_name"] == "Anas example"
        assert row["master_com_name"] == "Example Duck"
        assert row["master_family_name"] == "Anatidae"
        assert "master" in row["source_files"].split("; ")
        assert str(source_path) in row["source_files"].split("; ")
        assert master_column in row["source_fields"].split("; ")
        assert row["occurrences_in_latest_source"] == 1
        assert "scientific_name=Anas example" in row["source_examples"]

    absent_master_name = dictionary.loc[dictionary["source_name"] == "Cygnus sample"].iloc[0]
    assert absent_master_name["status"] == "exact_match"
    assert absent_master_name["master_taxon_id"] == 202
    assert absent_master_name["occurrences_in_latest_source"] == 0


def test_master_rename_retains_old_seed_as_approved_and_resets_latest_counts(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Old source spelling", "Local name", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    run_settings = settings(
        master=str(master_path),
        master_sheet="Sheet1",
        source=str(source_path),
        source_sheet="Sheet1",
        translation_dictionary=str(dictionary_path),
    )
    translate(run_settings)

    changed_master = master_frame().assign(ScientificName=["Anas novum", "Cygnus sample"])
    changed_master.to_excel(master_path, index=False)
    source_frame(
        [("Another new spelling", "Another local name", None, None, "Anatidae", "B")]
    ).to_excel(source_path, index=False)
    translate(run_settings)
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    old_master_name = dictionary.loc[dictionary["source_name"] == "Anas example"].iloc[0]
    current_master_name = dictionary.loc[dictionary["source_name"] == "Anas novum"].iloc[0]
    absent_source_name = dictionary.loc[dictionary["source_name"] == "Old source spelling"].iloc[0]

    assert old_master_name["status"] == "approved"
    assert old_master_name["master_taxon_id"] == 101
    assert old_master_name["master_sci_name"] == "Anas novum"
    assert current_master_name["status"] == "exact_match"
    assert current_master_name["master_taxon_id"] == 101
    assert absent_source_name["occurrences_in_latest_source"] == 0


def test_duplicate_master_names_are_seeded_as_ambiguous_unapproved(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    ambiguous_master = master_frame().assign(ScientificName=["Anas example", "Anas example"])
    ambiguous_master.to_excel(master_path, index=False)
    source_frame([("Unmatched name", "Unknown common", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    ambiguous = dictionary.loc[
        (dictionary["source_name"] == "Anas example") & (dictionary["name_type"] == "scientific")
    ].iloc[0]

    assert ambiguous["status"] == "unapproved"
    assert pd.isna(ambiguous["master_taxon_id"])
    assert "ambiguous master name" in ambiguous["notes"].casefold()


def test_master_seed_detects_approved_exact_name_conflict_absent_from_source(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Unrelated source name", "Local name", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Anas example",
                    "scientific",
                    202,
                    "Cygnus sample",
                    "Sample Swan",
                    "Anatidae",
                    "approved",
                )
            ]
        ).to_excel(writer, sheet_name="translations", index=False)

    with pytest.raises(ValueError, match="Approved translation") as error:
        translate(
            settings(
                master=str(master_path),
                master_sheet="Sheet1",
                source=str(source_path),
                source_sheet="Sheet1",
                translation_dictionary=str(dictionary_path),
            )
        )

    message = str(error.value)
    assert "exact match evidence from source field(s) ScientificName" in message
    assert "taxon ID 101" in message


def test_exact_scientific_match_links_corresponding_common_and_split_aliases(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    matched_path = tmp_path / "source_translated.csv"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            (
                "Anas example",
                "Example Duck",
                "Old sci one, Old sci two; Old sci three | Old sci four",
                "Old common one, Old common two; Old common three | Old common four",
                "Anatidae",
                "A",
            )
        ]
    ).to_excel(source_path, index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(matched_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")

    for alias, name_type, field in [
        ("Example Duck", "common", "common_name"),
        ("Old sci one", "scientific", "scientific_nme_synonym"),
        ("Old sci two", "scientific", "scientific_nme_synonym"),
        ("Old sci three", "scientific", "scientific_nme_synonym"),
        ("Old sci four", "scientific", "scientific_nme_synonym"),
        ("Old common one", "common", "common_nme_synonym"),
        ("Old common two", "common", "common_nme_synonym"),
        ("Old common three", "common", "common_nme_synonym"),
        ("Old common four", "common", "common_nme_synonym"),
    ]:
        row = dictionary.loc[
            (dictionary["source_name"] == alias) & (dictionary["name_type"] == name_type)
        ].iloc[0]
        expected_status = "exact_match" if alias == "Example Duck" else "unapproved"
        assert row["status"] == expected_status
        assert row["master_taxon_id"] == 101
        assert row["master_sci_name"] == "Anas example"
        assert row["master_com_name"] == "Example Duck"
        assert {"scientific_name", field}.issubset(set(row["source_fields"].split("; ")))


def test_exact_alternate_scientific_name_suggests_same_taxon_for_other_scientific_names(
    tmp_path,
):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master = pd.DataFrame(
        {
            "ScientificName": ["Bubulcus ibis"],
            "CommonNameBA": ["Cattle Egret"],
            "SpeciesID": [977],
            "FamilyScientificName": ["Ardeidae"],
        }
    )
    master.to_excel(master_path, index=False)
    source_frame(
        [
            (
                "Bubulcus coromandus",
                "Eastern Cattle Egret",
                "Ardea ibis, Bubulcus ibis; Ardeola ibis",
                "Eastern Cattle Egret; Regional Egret",
                "Ardeidae",
                "A",
            ),
            (
                "Ardea ibis",
                "Eastern Cattle Egret",
                "Bubulcus ibis",
                None,
                "Ardeidae",
                "B",
            ),
        ]
    ).to_excel(source_path, index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    translated = pd.read_csv(tmp_path / "source_translated.csv")

    for name, expected_status in [
        ("Bubulcus ibis", "exact_match"),
        ("Bubulcus coromandus", "unapproved"),
        ("Ardea ibis", "unapproved"),
        ("Ardeola ibis", "unapproved"),
    ]:
        row = dictionary.loc[
            (dictionary["source_name"] == name) & (dictionary["name_type"] == "scientific")
        ].iloc[0]
        assert row["status"] == expected_status
        assert row["master_taxon_id"] == 977
        assert row["master_sci_name"] == "Bubulcus ibis"
        assert row["master_com_name"] == "Cattle Egret"
        assert row["master_family_name"] == "Ardeidae"
        assert {
            "scientific_name",
            "scientific_nme_synonym",
        }.issubset(set(row["source_fields"].split("; ")))
    for name, field in [
        ("Eastern Cattle Egret", "common_name"),
        ("Regional Egret", "common_nme_synonym"),
    ]:
        row = dictionary.loc[
            (dictionary["source_name"] == name) & (dictionary["name_type"] == "common")
        ].iloc[0]
        assert row["status"] == "unapproved"
        assert row["master_taxon_id"] == 977
        assert row["master_sci_name"] == "Bubulcus ibis"
        assert row["master_com_name"] == "Cattle Egret"
        assert row["master_family_name"] == "Ardeidae"
        assert {"scientific_name", field}.issubset(set(row["source_fields"].split("; ")))
    assert translated["master_taxon_id"].isna().all()


def test_common_candidate_does_not_overwrite_existing_approved_mapping(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master = pd.DataFrame(
        {
            "ScientificName": ["Bubulcus ibis", "Cygnus sample"],
            "CommonNameBA": ["Cattle Egret", "Sample Swan"],
            "SpeciesID": [977, 202],
            "FamilyScientificName": ["Ardeidae", "Anatidae"],
        }
    )
    master.to_excel(master_path, index=False)
    source_frame(
        [
            (
                "Bubulcus coromandus",
                "Eastern Cattle Egret",
                "Bubulcus ibis",
                "Legacy common candidate",
                "Ardeidae",
                "A",
            )
        ]
    ).to_excel(source_path, index=False)
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Eastern Cattle Egret",
                    "common",
                    202,
                    "Cygnus sample",
                    "Sample Swan",
                    "Anatidae",
                    "approved",
                ),
                (
                    "Legacy common candidate",
                    "common",
                    202,
                    "Cygnus sample",
                    "Sample Swan",
                    "Anatidae",
                    "exact_match",
                ),
            ]
        ).to_excel(writer, sheet_name="translations", index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    common = dictionary.loc[dictionary["source_name"] == "Eastern Cattle Egret"].iloc[0]

    assert common["status"] == "approved"
    assert common["master_taxon_id"] == 202
    assert common["master_sci_name"] == "Cygnus sample"
    assert common["master_com_name"] == "Sample Swan"

    legacy_candidate = dictionary.loc[dictionary["source_name"] == "Legacy common candidate"].iloc[
        0
    ]
    assert legacy_candidate["status"] == "unapproved"
    assert legacy_candidate["master_taxon_id"] == 977


def test_exact_match_conflicting_with_approved_taxon_stops_with_guidance(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Anas example", "Example Duck", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Anas example",
                    "scientific",
                    202,
                    "Cygnus sample",
                    "Sample Swan",
                    "Anatidae",
                    "approved",
                )
            ]
        ).to_excel(writer, sheet_name="translations", index=False)

    with pytest.raises(ValueError, match="Approved translation") as error:
        translate(
            settings(
                master=str(master_path),
                master_sheet="Sheet1",
                source=str(source_path),
                source_sheet="Sheet1",
                translation_dictionary=str(dictionary_path),
            )
        )

    message = str(error.value)
    assert "Anas example" in message
    assert "approved taxon ID 202" in message
    assert "exact match to taxon ID 101" in message
    assert "ScientificName" in message
    assert (
        "update the approved dictionary mapping or correct the source/master data"
        in message.casefold()
    )


def test_exact_match_agreeing_with_approved_taxon_preserves_approved_status(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Anas example", "Example Duck", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Anas example",
                    "scientific",
                    101,
                    "Anas example",
                    "Example Duck",
                    "Anatidae",
                    "approved",
                )
            ]
        ).to_excel(writer, sheet_name="translations", index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    match = dictionary.loc[dictionary["source_name"] == "Anas example"].iloc[0]

    assert match["status"] == "approved"
    assert match["master_taxon_id"] == 101


def test_primary_scientific_match_does_not_auto_approve_nonmatching_common_name(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Anas example", "Different common name", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "matched.xlsx"),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")
    common = dictionary.loc[dictionary["source_name"] == "Different common name"].iloc[0]

    assert common["status"] == "unapproved"
    assert common["master_taxon_id"] == 101
    assert common["master_sci_name"] == "Anas example"
    assert common["master_com_name"] == "Example Duck"
    assert common["master_family_name"] == "Anatidae"
    assert set(common["source_fields"].split("; ")) == {"scientific_name", "common_name"}


def test_master_common_name_matches_exactly_from_primary_or_alternate_common_field(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            (
                "Unrecognized scientific name",
                "Example Duck",
                None,
                "Example Duck; Local dialect",
                "Anatidae",
                "A",
            )
        ]
    ).to_excel(source_path, index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "matched.xlsx"),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")

    row = dictionary.loc[
        (dictionary["source_name"] == "Example Duck") & (dictionary["name_type"] == "common")
    ].iloc[0]
    assert row["status"] == "exact_match"
    assert row["master_taxon_id"] == 101
    assert row["master_sci_name"] == "Anas example"
    assert row["master_com_name"] == "Example Duck"
    assert row["master_family_name"] == "Anatidae"
    assert {
        "scientific_name",
        "common_name",
        "common_nme_synonym",
    }.issubset(set(row["source_fields"].split("; ")))

    matched = pd.read_csv(tmp_path / "source_translated.csv")
    assert pd.isna(matched.loc[0, "master_taxon_id"])


def test_run_replaces_legacy_comma_separated_alias_row_with_individual_names(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            (
                "Anas example",
                "Example Duck",
                "Old sci one, Old sci two",
                None,
                "Anatidae",
                "A",
            )
        ]
    ).to_excel(source_path, index=False)
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        pd.DataFrame(
            {
                "source_name": ["Old sci one, Old sci two"],
                "name_type": ["scientific"],
                "status": ["unapproved"],
                "source_fields": ["scientific_nme_synonym"],
            }
        ).to_excel(writer, sheet_name="translations", index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "matched.xlsx"),
        )
    )
    dictionary = pd.read_excel(dictionary_path, sheet_name="translations")

    assert "Old sci one, Old sci two" not in dictionary["source_name"].tolist()
    assert {"Old sci one", "Old sci two"}.issubset(set(dictionary["source_name"]))


def test_exact_mapping_is_preserved_as_approved_when_master_name_changes(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master = master_frame().assign(ScientificName=["Anas renamed", "Cygnus sample"])
    master.to_excel(master_path, index=False)
    source_frame([("Anas example", "Example Duck", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Anas example",
                    "scientific",
                    101,
                    "Anas example",
                    "Example Duck",
                    "Anatidae",
                    "exact_match",
                )
            ]
        ).to_excel(writer, sheet_name="translations", index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "matched.xlsx"),
        )
    )
    translations = pd.read_excel(dictionary_path, sheet_name="translations")
    old_name = translations.loc[translations["source_name"] == "Anas example"].iloc[0]

    assert old_name["status"] == "approved"
    assert old_name["master_sci_name"] == "Anas renamed"


def test_legacy_approved_and_reject_sheets_migrate_to_status_rows(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.xlsx"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source_frame([("Old Anas name", "Local", None, None, "Anatidae", "A")]).to_excel(
        source_path, index=False
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        pd.DataFrame(
            {
                "source_name": ["Old Anas name"],
                "name_type": ["scientific"],
                "taxon_id": [101],
                "approved": [True],
                "master_scientific_name": ["Anas example"],
            }
        ).to_excel(writer, sheet_name="translations", index=False)
        pd.DataFrame(
            {"source_name": ["Out of scope"], "name_type": ["scientific"], "approved": [True]}
        ).to_excel(writer, sheet_name="rejects", index=False)

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            source_sheet="Sheet1",
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "matched.xlsx"),
        )
    )
    translations = pd.read_excel(dictionary_path, sheet_name="translations")

    assert (
        translations.loc[translations["source_name"] == "Old Anas name", "status"].iloc[0]
        == "approved"
    )
    assert (
        translations.loc[translations["source_name"] == "Out of scope", "status"].iloc[0]
        == "reject"
    )
    assert pd.ExcelFile(dictionary_path).sheet_names == ["translations", "master"]


def test_missing_blank_or_duplicate_master_taxon_ids_are_rejected():
    source = source_frame([])
    with pytest.raises(KeyError, match="SpeciesID"):
        match_names(master_frame().drop(columns="SpeciesID"), source, settings())

    blank = master_frame()
    blank.loc[1, "SpeciesID"] = pd.NA
    with pytest.raises(ValueError, match="blank taxon IDs"):
        match_names(blank, source, settings())

    duplicate = master_frame()
    duplicate.loc[1, "SpeciesID"] = 101
    with pytest.raises(ValueError, match="must be unique"):
        match_names(duplicate, source, settings())


def test_run_reads_csv_source_and_writes_four_master_columns(tmp_path):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.csv"
    dictionary_path = tmp_path / "dictionary.xlsx"
    matched_path = tmp_path / "source_translated.csv"
    master_frame().to_excel(master_path, index=False)
    source_frame(
        [
            ("Anas example", "Example Duck", None, None, "Anatidae", "A"),
            ("Anas example", "Example Duck", None, None, "Anatidae", "B"),
        ]
    ).to_csv(source_path, index=False, encoding="utf-8-sig")

    translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            translation_dictionary=str(dictionary_path),
            matched_output=str(matched_path),
        )
    )
    matched = pd.read_csv(matched_path)

    assert len(matched) == 2
    assert matched["master_taxon_id"].tolist() == [101, 101]
    assert matched["master_family_name"].tolist() == ["Anatidae", "Anatidae"]


def test_run_writes_translated_csv_using_scientific_then_blank_only_common_fallback(
    tmp_path, capsys
):
    master_path = tmp_path / "master.xlsx"
    source_path = tmp_path / "source.csv"
    dictionary_path = tmp_path / "dictionary.xlsx"
    master_frame().to_excel(master_path, index=False)
    source = source_frame(
        [
            ("Anas example", "Other name", None, None, "Anatidae", "sci"),
            ("Unknown scientific", "Legacy Duck", None, None, "Anatidae", "no fallback"),
            (None, "Legacy Duck", None, None, "Anatidae", "common fallback"),
            ("Rejected scientific", "Legacy Duck", None, None, "Anatidae", "reject sci"),
            (None, "Rejected common", None, None, "Anatidae", "reject common"),
            ("Unmapped scientific", "Unmapped common", None, None, "Anatidae", "unmapped"),
        ]
    )
    source.to_csv(source_path, index=False, encoding="utf-8-sig")
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        dictionary_frame(
            [
                (
                    "Legacy Duck",
                    "common",
                    202,
                    "Cygnus sample",
                    "Sample Swan",
                    "Anatidae",
                    "approved",
                ),
                ("Rejected scientific", "scientific", pd.NA, pd.NA, pd.NA, pd.NA, "reject"),
                ("Rejected common", "common", pd.NA, pd.NA, pd.NA, pd.NA, "reject"),
            ]
        ).to_excel(writer, sheet_name="translations", index=False)
    source_before = source_path.read_bytes()
    master_before = master_path.read_bytes()

    output_path, _ = translate(
        settings(
            master=str(master_path),
            master_sheet="Sheet1",
            source=str(source_path),
            translation_dictionary=str(dictionary_path),
            matched_output=str(tmp_path / "ignored.xlsx"),
        )
    )
    translated = pd.read_csv(output_path, dtype=str, keep_default_na=False)
    output = capsys.readouterr().out

    assert output_path == tmp_path / "source_translated.csv"
    assert len(translated) == 4
    assert translated["site"].tolist() == ["sci", "no fallback", "common fallback", "unmapped"]
    assert translated.loc[0, "master_taxon_id"] == "101"
    assert translated.loc[1, "master_taxon_id"] == ""
    assert translated.loc[2, "master_taxon_id"] == "202"
    assert translated.loc[3, "master_taxon_id"] == ""
    assert translated.columns[-4:].tolist() == [
        "master_taxon_id",
        "master_sci_name",
        "master_com_name",
        "master_family_name",
    ]
    assert "Translated rows by scientific name: 1" in output
    assert "Translated rows by common-name fallback: 1" in output
    assert "Rows that could not be translated: 2" in output
    assert source_path.read_bytes() == source_before
    assert master_path.read_bytes() == master_before
