# ==============================================================
# PHARMACOTHERAPY MONTHLY DATA UPDATE
#
# This script:
# 1. Imports the existing historical data
# 2. Imports the Read Code and Level lookup
# 3. Imports a monthly wide-format workbook
# 4. Converts the monthly data from wide to long
# 5. Safely removes suffixes added to duplicate Excel headings
# 6. Adds Code and Level
# 7. Filters to the selected practices
# 8. Replaces any existing data for the reporting month
# 9. Appends the new monthly data
# 10. Saves an updated Excel workbook
# ==============================================================


# --------------------------------------------------------------
# 1. Necessary libraries
# --------------------------------------------------------------

library(tidyverse)
library(readxl)
library(janitor)
library(openxlsx)
library(lubridate)


# --------------------------------------------------------------
# 2. Main folder
# --------------------------------------------------------------

folder <- paste0(
  "//conf/LIST_analytics/Grampian/",
  "Aberdeen City/Pharmacotherapy Dashboard"
)


# --------------------------------------------------------------
# 3. File paths
# --------------------------------------------------------------
## Previous file (change)
existing_file <- file.path(
  folder,
  "pharma_data_09_26.xlsx"
)

read_codes_file <- file.path(
  folder,
  "read_codes.xlsx"
)


# --------------------------------------------------------------
# 4. MONTHLY SETTINGS
#
# Change these settings for each monthly update
# --------------------------------------------------------------

monthly_file <- file.path(
  folder,
  "October_26_Consolidated_Read_Codes.xlsx"
)

reporting_month <- as.Date("2026-10-01")

monthly_sheet <- "Consolidated"


# Name of the output file
output_file <- file.path(
  folder,
  paste0(
    "pharma_data_",
    format(reporting_month, "%m_%y"),
    ".xlsx"
  )
)


# --------------------------------------------------------------
# 5. Practices to include
# --------------------------------------------------------------

practices <- c(
  "Albyn",
  "Bucksburn",
  "Calsayseat",
  "Camphill",
  "Cove",
  "Cults",
  "Danestone",
  "Elmbank",
  "Garthdee",
  "Gilbert Rd",
  "Great Western",
  "Hamilton",
  "Holburn",
  "Kings",
  "Kingswells",
  "Links",
  "Marywell",
  "New Dyce",
  "Newburn",
  "Oldmachar",
  "Peterculter",
  "Rubislaw",
  "Scotstown",
  "Torry",
  "Westburn",
  "Whinhill",
  "Woodside"
)


# --------------------------------------------------------------
# 6. Check that the files exist
# --------------------------------------------------------------

required_files <- c(
  existing_file,
  read_codes_file,
  monthly_file
)

missing_files <- required_files[
  !file.exists(required_files)
]

if (length(missing_files) > 0) {
  stop(
    paste0(
      "The following file(s) could not be found:\n",
      paste(
        missing_files,
        collapse = "\n"
      )
    )
  )
}


# --------------------------------------------------------------
# 7. Function to standardise activity descriptions
# --------------------------------------------------------------
# The same cleaning method is applied to:
# - monthly activity column headings
# - activity descriptions in the Read Code lookup
# --------------------------------------------------------------

create_activity_key <- function(x) {
  x %>%
    as.character() %>%
    str_squish() %>%
    str_to_lower() %>%
    janitor::make_clean_names()
}


# --------------------------------------------------------------
# 8. Import existing historical data
# --------------------------------------------------------------

pharma_data <- read_excel(
  existing_file
) %>%
  clean_names()


# --------------------------------------------------------------
# 9. Check required historical columns
# --------------------------------------------------------------

required_historical_columns <- c(
  "date",
  "practice",
  "band",
  "role",
  "code",
  "activity"
)

missing_historical_columns <- setdiff(
  required_historical_columns,
  names(pharma_data)
)

if (length(missing_historical_columns) > 0) {
  stop(
    paste0(
      "The existing data file is missing these columns: ",
      paste(
        missing_historical_columns,
        collapse = ", "
      )
    )
  )
}


# --------------------------------------------------------------
# 10. Standardise historical data
# --------------------------------------------------------------

pharma_data <- pharma_data %>%
  transmute(
    date = as.Date(date),
    
    practice = str_squish(
      as.character(practice)
    ),
    
    band = str_squish(
      as.character(band)
    ),
    
    role = str_squish(
      as.character(role)
    ),
    
    code = str_squish(
      as.character(code)
    ),
    
    activity = as.numeric(activity)
  )


# --------------------------------------------------------------
# 11. Standardise historical practice names
# --------------------------------------------------------------

pharma_data <- pharma_data %>%
  mutate(
    practice = recode(
      practice,
      "Gilbert Road" = "Gilbert Rd",
      "Old Machar" = "Oldmachar"
    )
  )


# --------------------------------------------------------------
# 12. Filter historical data to selected practices
# --------------------------------------------------------------

pharma_data <- pharma_data %>%
  filter(
    practice %in% practices
  )


# --------------------------------------------------------------
# 13. Import Read Code lookup
# --------------------------------------------------------------

read_codes <- read_excel(
  read_codes_file,
  sheet = "Sheet1"
) %>%
  clean_names()


# --------------------------------------------------------------
# 14. Check required lookup columns
# --------------------------------------------------------------

required_lookup_columns <- c(
  "activity",
  "code",
  "level"
)

missing_lookup_columns <- setdiff(
  required_lookup_columns,
  names(read_codes)
)

if (length(missing_lookup_columns) > 0) {
  stop(
    paste0(
      "The Read Code lookup is missing these columns: ",
      paste(
        missing_lookup_columns,
        collapse = ", "
      )
    )
  )
}


# --------------------------------------------------------------
# 15. Create cleaned Read Code lookup
# --------------------------------------------------------------

read_codes_lookup <- read_codes %>%
  transmute(
    activity_description = str_squish(
      as.character(activity)
    ),
    
    activity_key = create_activity_key(
      activity
    ),
    
    code = str_squish(
      as.character(code)
    ),
    
    level = str_squish(
      as.character(level)
    )
  ) %>%
  filter(
    !is.na(activity_key),
    activity_key != "",
    !is.na(code),
    code != ""
  ) %>%
  distinct(
    activity_key,
    code,
    level,
    .keep_all = TRUE
  )


# --------------------------------------------------------------
# 16. Check for conflicting lookup entries
# --------------------------------------------------------------
# An activity should only map to one Code and Level.

conflicting_activity_lookup <- read_codes_lookup %>%
  distinct(
    activity_key,
    code,
    level
  ) %>%
  count(
    activity_key,
    name = "number_of_mappings"
  ) %>%
  filter(
    number_of_mappings > 1
  )

if (nrow(conflicting_activity_lookup) > 0) {
  print(conflicting_activity_lookup)
  
  stop(
    paste(
      "Some activity descriptions map to more than one",
      "Code or Level in the Read Code lookup."
    )
  )
}


# --------------------------------------------------------------
# 17. Create Code-to-Level lookup
# --------------------------------------------------------------

code_level_lookup <- read_codes_lookup %>%
  select(
    code,
    level
  ) %>%
  distinct()


# Check that a Code does not map to multiple Levels
conflicting_code_levels <- code_level_lookup %>%
  count(
    code,
    name = "number_of_levels"
  ) %>%
  filter(
    number_of_levels > 1
  )

if (nrow(conflicting_code_levels) > 0) {
  print(conflicting_code_levels)
  
  stop(
    "Some Read Codes map to more than one Level."
  )
}


# --------------------------------------------------------------
# 18. Add Level to historical data
# --------------------------------------------------------------

pharma_data <- pharma_data %>%
  left_join(
    code_level_lookup,
    by = "code"
  ) %>%
  select(
    date,
    practice,
    band,
    role,
    code,
    level,
    activity
  )


# --------------------------------------------------------------
# 19. Report historical Codes without a Level
# --------------------------------------------------------------

unmatched_historical_codes <- pharma_data %>%
  filter(
    is.na(level),
    !is.na(code),
    code != ""
  ) %>%
  distinct(code) %>%
  arrange(code)

if (nrow(unmatched_historical_codes) > 0) {
  message(
    "Warning: some historical Codes do not have a Level."
  )
  
  print(unmatched_historical_codes)
}


# --------------------------------------------------------------
# 20. Import monthly data
# --------------------------------------------------------------
# clean_names() makes duplicate headings unique.
#
# For example:
# drug_not_availab_out_of_stock
# drug_not_availab_out_of_stock_2
# drug_not_availab_out_of_stock_102
# --------------------------------------------------------------

monthly_data <- read_excel(
  monthly_file,
  sheet = monthly_sheet
) %>%
  clean_names()


# --------------------------------------------------------------
# 21. Check monthly identifier columns
# --------------------------------------------------------------

required_monthly_columns <- c(
  "gp_practice",
  "band",
  "role"
)

missing_monthly_columns <- setdiff(
  required_monthly_columns,
  names(monthly_data)
)

if (length(missing_monthly_columns) > 0) {
  stop(
    paste0(
      "The monthly workbook is missing these columns: ",
      paste(
        missing_monthly_columns,
        collapse = ", "
      )
    )
  )
}


# --------------------------------------------------------------
# 22. Standardise monthly practice names
# --------------------------------------------------------------

monthly_data <- monthly_data %>%
  mutate(
    gp_practice = str_squish(
      as.character(gp_practice)
    ),
    
    gp_practice = recode(
      gp_practice,
      "Gilbert Road" = "Gilbert Rd",
      "Old Machar" = "Oldmachar"
    )
  )


# --------------------------------------------------------------
# 23. Check monthly practice names before filtering
# --------------------------------------------------------------

monthly_practices_not_in_list <- monthly_data %>%
  distinct(gp_practice) %>%
  filter(
    !is.na(gp_practice),
    !gp_practice %in% practices
  ) %>%
  arrange(gp_practice)

if (nrow(monthly_practices_not_in_list) > 0) {
  message(
    "The monthly file contains practices outside the selected list:"
  )
  
  print(monthly_practices_not_in_list)
}


# --------------------------------------------------------------
# 24. Filter monthly data to selected practices
# --------------------------------------------------------------

monthly_data <- monthly_data %>%
  filter(
    gp_practice %in% practices
  )


# --------------------------------------------------------------
# 25. Check that monthly data remains after filtering
# --------------------------------------------------------------

if (nrow(monthly_data) == 0) {
  stop(
    paste(
      "No monthly records remained after filtering",
      "to the selected practices."
    )
  )
}


# --------------------------------------------------------------
# 26. Report selected practices absent from monthly file
# --------------------------------------------------------------

missing_practices <- setdiff(
  practices,
  unique(monthly_data$gp_practice)
)

if (length(missing_practices) > 0) {
  message(
    paste0(
      "The following selected practices are absent ",
      "from this monthly file:\n",
      paste(
        missing_practices,
        collapse = ", "
      )
    )
  )
}


# --------------------------------------------------------------
# 27. Identify activity columns
# --------------------------------------------------------------
# These columns are identifiers or totals and should not be
# treated as individual activities.

non_activity_columns <- c(
  "gp_practice",
  "staff_id",
  "band",
  "role",
  "grand_total"
)

activity_columns <- setdiff(
  names(monthly_data),
  non_activity_columns
)

if (length(activity_columns) == 0) {
  stop(
    "No activity columns were identified in the monthly file."
  )
}


# --------------------------------------------------------------
# 28. Convert monthly data from wide to long
# --------------------------------------------------------------

monthly_long <- monthly_data %>%
  pivot_longer(
    cols = all_of(activity_columns),
    names_to = "activity_column",
    values_to = "activity"
  ) %>%
  mutate(
    # This is the complete cleaned Excel column name
    activity_key_original = create_activity_key(
      activity_column
    ),
    
    # This is a possible duplicate-heading version with
    # a final underscore and number removed
    activity_key_without_suffix = str_remove(
      activity_key_original,
      "_[0-9]+$"
    ),
    
    activity = suppressWarnings(
      as.numeric(activity)
    )
  ) %>%
  filter(
    !is.na(activity),
    activity > 0
  )


# --------------------------------------------------------------
# 29. Safely select the correct activity matching key
# --------------------------------------------------------------
# Rules:
#
# 1. If the complete name exists in the lookup, use it.
#
# 2. Otherwise, remove the final numeric suffix only when the
#    resulting name exists in the lookup.
#
# 3. If neither version exists in the lookup, keep the complete
#    name so it is included in the unmatched-activity report.
#
# This prevents a genuine activity ending in a number from being
# incorrectly changed when its full name exists in the lookup.
# --------------------------------------------------------------

valid_activity_keys <- read_codes_lookup$activity_key

monthly_long <- monthly_long %>%
  mutate(
    activity_key = case_when(
      activity_key_original %in% valid_activity_keys ~
        activity_key_original,
      
      activity_key_without_suffix %in% valid_activity_keys ~
        activity_key_without_suffix,
      
      TRUE ~
        activity_key_original
    ),
    
    suffix_removed = (
      activity_key != activity_key_original
    )
  )


# --------------------------------------------------------------
# 30. Review where suffixes were removed
# --------------------------------------------------------------

suffix_changes <- monthly_long %>%
  filter(suffix_removed) %>%
  distinct(
    activity_column,
    activity_key_original,
    activity_key
  ) %>%
  arrange(
    activity_key,
    activity_key_original
  )

cat(
  "\nNumber of unique suffixed headings corrected:",
  nrow(suffix_changes),
  "\n"
)

if (nrow(suffix_changes) > 0) {
  print(suffix_changes)
}


# --------------------------------------------------------------
# 31. Join Code and Level to monthly records
# --------------------------------------------------------------

monthly_long <- monthly_long %>%
  left_join(
    read_codes_lookup %>%
      select(
        activity_key,
        activity_description,
        code,
        level
      ),
    by = "activity_key"
  )


# --------------------------------------------------------------
# 32. Check for unmatched activities
# --------------------------------------------------------------

unmatched_activities <- monthly_long %>%
  filter(
    is.na(code)
  ) %>%
  group_by(
    activity_column,
    activity_key_original,
    activity_key
  ) %>%
  summarise(
    number_of_rows = n(),
    total_activity = sum(
      activity,
      na.rm = TRUE
    ),
    .groups = "drop"
  ) %>%
  arrange(
    desc(total_activity),
    activity_column
  )


# Stop before appending if any activities remain unmatched
if (nrow(unmatched_activities) > 0) {
  print(unmatched_activities)
  
  stop(
    paste0(
      nrow(unmatched_activities),
      " unique activity heading(s) did not match ",
      "the Read Code lookup. ",
      "Review the unmatched_activities object."
    )
  )
}


# --------------------------------------------------------------
# 33. Create final monthly dataset
# --------------------------------------------------------------

monthly_final <- monthly_long %>%
  transmute(
    date = reporting_month,
    
    practice = str_squish(
      as.character(gp_practice)
    ),
    
    band = str_squish(
      as.character(band)
    ),
    
    role = str_squish(
      as.character(role)
    ),
    
    code = str_squish(
      as.character(code)
    ),
    
    level = str_squish(
      as.character(level)
    ),
    
    activity = as.numeric(activity)
  )


# --------------------------------------------------------------
# 34. Aggregate duplicated activity columns and staff records
# --------------------------------------------------------------
# This is where duplicated Excel activity columns are combined.
#
# Data is aggregated to:
# Month + Practice + Band + Role + Code + Level
# --------------------------------------------------------------

monthly_final <- monthly_final %>%
  group_by(
    date,
    practice,
    band,
    role,
    code,
    level
  ) %>%
  summarise(
    activity = sum(
      activity,
      na.rm = TRUE
    ),
    .groups = "drop"
  )


# --------------------------------------------------------------
# 35. Check required monthly fields
# --------------------------------------------------------------

missing_required_values <- monthly_final %>%
  filter(
    is.na(date) |
      is.na(practice) |
      practice == "" |
      is.na(band) |
      band == "" |
      is.na(role) |
      role == "" |
      is.na(code) |
      code == "" |
      is.na(level) |
      level == "" |
      is.na(activity)
  )

if (nrow(missing_required_values) > 0) {
  print(missing_required_values)
  
  stop(
    paste(
      "Missing values were found in required monthly fields.",
      "The data has not been appended."
    )
  )
}


# --------------------------------------------------------------
# 36. Check for negative activity values
# --------------------------------------------------------------

negative_activity <- monthly_final %>%
  filter(
    activity < 0
  )

if (nrow(negative_activity) > 0) {
  print(negative_activity)
  
  stop(
    "Negative activity values were found."
  )
}


# --------------------------------------------------------------
# 37. Check monthly duplicates after aggregation
# --------------------------------------------------------------

monthly_duplicates <- monthly_final %>%
  count(
    date,
    practice,
    band,
    role,
    code,
    level,
    name = "number_of_rows"
  ) %>%
  filter(
    number_of_rows > 1
  )

if (nrow(monthly_duplicates) > 0) {
  print(monthly_duplicates)
  
  stop(
    "Duplicate monthly records remain after aggregation."
  )
}


# --------------------------------------------------------------
# 38. Produce monthly summary
# --------------------------------------------------------------

monthly_summary <- monthly_final %>%
  summarise(
    reporting_month = first(date),
    
    number_of_practices = n_distinct(
      practice
    ),
    
    number_of_roles = n_distinct(
      role
    ),
    
    number_of_codes = n_distinct(
      code
    ),
    
    number_of_records = n(),
    
    total_activity = sum(
      activity,
      na.rm = TRUE
    )
  )

print(monthly_summary)


# --------------------------------------------------------------
# 39. Produce summary by Level
# --------------------------------------------------------------

monthly_level_summary <- monthly_final %>%
  group_by(level) %>%
  summarise(
    number_of_records = n(),
    
    total_activity = sum(
      activity,
      na.rm = TRUE
    ),
    
    .groups = "drop"
  ) %>%
  arrange(level)

print(monthly_level_summary)


# --------------------------------------------------------------
# 40. Compare totals before and after aggregation
# --------------------------------------------------------------
# The overall monthly activity total should not change when
# duplicated columns and staff rows are aggregated.

total_before_aggregation <- sum(
  monthly_long$activity,
  na.rm = TRUE
)

total_after_aggregation <- sum(
  monthly_final$activity,
  na.rm = TRUE
)

if (!isTRUE(all.equal(
  total_before_aggregation,
  total_after_aggregation
))) {
  stop(
    paste(
      "The monthly total changed during aggregation.",
      "The updated file has not been created."
    )
  )
}

cat(
  "\nTotal before aggregation:",
  total_before_aggregation,
  "\n"
)

cat(
  "Total after aggregation:",
  total_after_aggregation,
  "\n"
)


# --------------------------------------------------------------
# 41. Remove existing records for reporting month
# --------------------------------------------------------------
# This makes the script safe to rerun.
#
# Existing records for the reporting month are replaced rather
# than duplicated.
# --------------------------------------------------------------

pharma_data_without_month <- pharma_data %>%
  filter(
    floor_date(
      date,
      unit = "month"
    ) != reporting_month
  )


# --------------------------------------------------------------
# 42. Append monthly data
# --------------------------------------------------------------

pharma_data_updated <- bind_rows(
  pharma_data_without_month,
  monthly_final
) %>%
  select(
    date,
    practice,
    band,
    role,
    code,
    level,
    activity
  ) %>%
  arrange(
    date,
    practice,
    band,
    role,
    code
  )


# --------------------------------------------------------------
# 43. Final row-count check
# --------------------------------------------------------------

expected_rows <- (
  nrow(pharma_data_without_month) +
    nrow(monthly_final)
)

if (nrow(pharma_data_updated) != expected_rows) {
  stop(
    paste(
      "The final row count does not equal",
      "the expected row count."
    )
  )
}


# --------------------------------------------------------------
# 44. Final date check
# --------------------------------------------------------------

records_for_reporting_month <- pharma_data_updated %>%
  filter(
    floor_date(
      date,
      unit = "month"
    ) == reporting_month
  )

if (nrow(records_for_reporting_month) != nrow(monthly_final)) {
  stop(
    paste(
      "The final number of records for the reporting month",
      "does not match the cleaned monthly data."
    )
  )
}


# --------------------------------------------------------------
# 45. Print final update information
# --------------------------------------------------------------

cat(
  "\nReporting month:",
  format(
    reporting_month,
    "%B %Y"
  ),
  "\n"
)

cat(
  "Unique suffixed headings corrected:",
  nrow(suffix_changes),
  "\n"
)

cat(
  "Monthly records added:",
  nrow(monthly_final),
  "\n"
)

cat(
  "Monthly activity total:",
  sum(
    monthly_final$activity,
    na.rm = TRUE
  ),
  "\n"
)

cat(
  "Monthly practices:",
  n_distinct(
    monthly_final$practice
  ),
  "\n"
)

cat(
  "Updated dataset records:",
  nrow(pharma_data_updated),
  "\n"
)

cat(
  "Updated date range:",
  format(
    min(
      pharma_data_updated$date,
      na.rm = TRUE
    ),
    "%B %Y"
  ),
  "to",
  format(
    max(
      pharma_data_updated$date,
      na.rm = TRUE
    ),
    "%B %Y"
  ),
  "\n"
)


# --------------------------------------------------------------
# 46. Save updated data
# --------------------------------------------------------------

write.xlsx(
  pharma_data_updated,
  file = output_file,
  sheetName = "Data",
  overwrite = TRUE
)

cat(
  "\nUpdated file saved to:\n",
  output_file,
  "\n"
)


# --------------------------------------------------------------
# 47. Objects available to review in RStudio
# --------------------------------------------------------------

# Cleaned records for the reporting month
View(monthly_final)

# Full updated dataset
View(pharma_data_updated)

# Summary by Level
View(monthly_level_summary)

# Activity headings whose duplicate suffixes were removed
View(suffix_changes)