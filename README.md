# Project Title

Species Name Matcher

## Summary

A translator to map alternative species name records (valid synonyms, spelling errors, regional
common names) to an authoritative standard master species name list.

## Fundamental Principles

The configured master list is the accepted source of truth. Its taxon ID is the stable identity for a
species; scientific, common, and family names are current display values that can change over time.

A translation dictionary records how source names relate to those stable IDs. It keeps the current
master names alongside each ID, while preserving the source-name variants and evidence used to review
them.

Dictionary status records the decision for each name: `exact_match` marks a unique exact master-name
match, `unapproved` needs review, `approved` is a reviewed mapping, and `reject` marks an out-of-scope
name. Only `approved` and `exact_match` entries with an ID in the current master list can translate
observations.

## User Guide - Translating Species Names

### Setup and run

Use Python 3.10 or later. Install the project dependencies with `pip install -e .`.

Set the master, source, and dictionary paths in `config.py`, along with the column names that identify
the taxon ID, scientific name, and common name. The master must contain these columns;
taxon IDs must be nonblank and unique. The source can be CSV or Excel. Set `source_sheet` for an Excel
source. Alternate scientific and common-name columns are optional; they are used when configured and
present in the source.

Run the translator from the project directory:

```sh
python species_matching.py
```

### Review the dictionary

Each run updates the configured dictionary workbook. Use its `translations` sheet as the review
queue: filter by `status`, then assign a master taxon ID and mark a reviewed mapping `approved`, or
mark an out-of-scope name `reject`. New source variants are added as `unapproved`; suggestions in
their master lookup fields are for review and do not approve a mapping. Counts describe the latest
source run and reset on the next run.

The workbook also has a `master` sheet with the current master table for reference. It is replaced on
each run. The dictionary retains existing variants, including old master names associated with their
stable taxon ID after a rename.

### Translated output

The translator writes `<source_stem>_translated.csv` beside the source. It adds
`master_taxon_id`, `master_sci_name`, `master_com_name`, and `master_family_name` from the dictionary.
It checks the source scientific name first and uses the common name only when the scientific name is
blank. Rejected rows are omitted; other rows remain in the output, including rows without a match.
The run prints counts for scientific matches, common-name fallbacks, unmatched rows, and rejected
rows. The source and master files are left unchanged.

## Disclaimer
This workbook was built for a single project and not for production work on other data.
The code may be usable but also may contain `grotty hacks` that there was not time to polish out.
Provided `as is` under a [Creative Commons  (CC BY 4.0) Attribution 4.0 International](https://creativecommons.org/licenses/by/4.0/).


# Contact
- Dr Shane Brooks
- shane@brooks.eco
- https://brooks.eco

<a href="https:\\brooks.eco">![logoBrooks](logoBrooks.png)</a>
