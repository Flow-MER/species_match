## Species-name matching plan

The configured master species list is the project's accepted source of truth. The configured master
taxon ID field (`master_taxon_id`) identifies each species permanently for matching purposes. The
waterbird example uses `SpeciesID`. Master scientific and common names are current display values;
translations point to the ID so those names can be edited without breaking associations.

1. **Validate the master list.** Require the configured scientific name, common name, and taxon ID
   columns. Taxon IDs must be non-blank and unique.

2. **Reduce to unique source-name combinations first.** Read the configured name fields from the CSV
   or Excel source, keep one row per distinct combination, and perform matching on that smaller
   table. Accumulate each encountered source name in the dictionary. Check the primary and each
   split alternate scientific name independently against master scientific names. A unique exact
   match is populated from the master and set to `exact_match`. When one unique taxon is identified
   by exact scientific names in a row, populate the other scientific names absent from the master as
   unapproved suggestions to that taxon. If exact names in that row identify multiple taxa, leave
   suggestions blank. Split alternate-name lists on commas, semicolons, or pipes and record source
   field provenance for each relationship. Match common names against the master common-name column;
   names absent from the master receive unapproved suggestions when an exact scientific name on the
   same source row identifies one unique taxon.

3. **Apply dictionary decisions.** The dictionary maps each source name variant to a master taxon
   ID and stores the current master scientific, common, and family names. Variants may be synonyms,
   spelling errors, abbreviations, or regional names. Project leaders set mappings to `approved` or
   out-of-scope names to `reject`. The matcher applies only `approved` and `exact_match` rows with an
   ID in the current master list. Stop with an actionable error if exact-name evidence conflicts
   with an approved taxon ID; preserve the approved status when exact evidence agrees. An approved
   ID missing from the current master also stops the run for correction.

4. **Accumulate and review variants in the dictionary.** Seed unique current master scientific and
   common names in `translations` as `exact_match` rows with `master` provenance. Add each previously
   unseen source name with its type, `status = unapproved`, source fields and files, occurrence count,
   source examples, and notes. Merge source provenance and examples into seeded master rows when they
   occur in source data. Master lookup fields may be prefilled as a candidate when an exact scientific
   name in the same row identifies one unique taxon. Project leaders filter by status, assign a master
   taxon ID, and approve a relationship. Reset latest-source counts each run; retain old master names
   on their stable taxon ID after a rename. Existing variants are updated with new observations and
   context rather than duplicated on later runs.

5. **Maintain out-of-scope decisions.** Set `status = reject` in the same dictionary sheet so known
   out-of-scope names are not repeatedly reviewed and can be filtered from matched observations.

6. **Write translated observations.** After dictionary accumulation is complete, stream the original
   source observations into `<source_stem>_translated.csv`. Look up the source scientific name first;
   use the source common name only when the scientific name is blank. Omit rows whose selected
   dictionary entry has `status = reject`. Retain other rows, including untranslated rows with blank
   master fields, and attach `master_taxon_id`, `master_sci_name`, `master_com_name`, and
   `master_family_name` from the dictionary. Print counts for scientific-name matches, common-name
   fallbacks, untranslated rows, and rejected rows.

7. **Preserve the inputs.** Read the configured master and source files without modifying them.
   Save the translated CSV beside the source and update the configured translation dictionary. Store
   a current copy of the configured master table in a `master` sheet in the dictionary workbook,
   with the configured taxon ID, scientific name, common name, and family columns first, retaining
   their master headings, and any remaining master columns after them. Replace the reference sheet
   on every run.
