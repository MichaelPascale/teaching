# Generates a formatted class roster for printing as an attendance sheet. The
# output is an Excel workbook which can be converted to PDF.
# Michael Pascale, Fall 2025

library(dplyr)
library(readr)
library(purrr)
library(tidyr)
library(stringr)
library(lubridate)
library(openxlsx)


#### Create Consolidated Roster ####

files <- c(
  B2='roster/sis_roster_secb2.csv',
  B3='roster/sis_roster_secb3.csv'
)

# Extract only relevant information from SIS records to a table.
roster <- files |>
  map_dfr(read_csv, .id='Section') |>
  separate_wider_delim(Name, ', ', names=c('Last Name', 'First Name')) |>
  mutate(
    Username  = str_extract(`Email Address`, '^.*(?=@)'),
    Level     = factor(Level, c("First Year", "Sophomore", "Junior", "Senior")),
    `Plan(s)` = as.factor(`Plan(s)`),
    Enrolled  = mdy(str_extract(Status, '\\d{2}/\\d{2}/\\d{4}')),
    Pronouns  = as.factor(Pronouns),
    Section   = factor(Section, paste0('B', 2:3))
  ) |>
  select(
    # Blackboard column names and order.
    `Last Name`, `First Name`, Username, `Student ID`, `Email Address`, Section,
    Enrolled, Pronouns, Plan=`Plan(s)`, Level
  ) |>
  arrange(`Last Name`, `First Name`)

# Write out one combined roster for all course sections
roster |> write_csv(str_glue("roster/roster_merged_{today()}.csv"))

#### Attendance Sheets ####

# Create an Excel workbook with openxlsx
sheet <- str_glue("B1 Roster as of {today()}")

wb <- createWorkbook()
addWorksheet(wb, sheet)

# Format the header so that it includes the date generated
header <- c(str_glue("Section B1 Roster as of {today()}, &[Page] of &[Pages]"), NA, NA)
setHeaderFooter(wb, sheet, header)

header_style <- createStyle(
  textDecoration = "bold",
  halign = "center",
  fgFill = "#D9E1F2"
)

# Create lines for each student with last name, first, name, student id, and signature box.
toprint <- select(roster, 1:2, 4)
nr = nrow(toprint)
writeData(wb, sheet, toprint, headerStyle = header_style)
writeData(wb, sheet, "Signature", startCol = 4, startRow = 1)
addStyle(wb, sheet, style=header_style, cols=4, rows=1)

# Alternate row colors
conditionalFormatting(
  wb, sheet,
  cols = 1:4,
  rows = 2:(nr + 1),
  type = "expression",
  rule = "MOD(ROW(),2)=0",
  style = createStyle(bgFill = "#F2F2F2")
)

border_style <- createStyle(border = "topBottom", valign = "center")
addStyle(
  wb, sheet,
  style = border_style,
  rows = 2:(nr + 1),
  cols = 1:4,
  gridExpand = TRUE
)


setColWidths(wb, sheet, cols = 4, widths = 40)
setColWidths(wb, sheet, cols = 1:2, widths = 17)
setRowHeights(wb, sheet, rows = 1:(nr + 1), heights = 25)

# Write out to an Excel file for printing.
saveWorkbook(wb, str_glue("roster/attendance_B1_{today()}.xlsx"), overwrite = TRUE)



#### Accomodations List ####

# Join latest student information from the roster to the list of student ids
# for those students with academic accomodations.
acc <- read_csv("roster/accomodations.csv") |>
  rename(`Student ID`=SID) |> select(-c(2:3)) |> left_join(roster)

write.csv(acc, 'roster/accomodations_email.csv')
