# Independently created educational example — no real employer data.
# Emulates an upstream daily job that generates a fictional extract.
# Original workplace context used Datasphere data processed by R through Azure.
# This script has NO SAP/Datasphere or Azure connectivity.
# Run: Rscript scripts/generate_synthetic_extract.R [output-folder]

args <- commandArgs(trailingOnly = TRUE)
out_dir <- if (length(args) >= 1) args[[1]] else "data"
dir.create(out_dir, recursive = TRUE, showWarnings = FALSE)

items <- sprintf("SKU-%03d", 1:12)
ports <- c("Shanghai", "Ningbo")
historical <- expand.grid(
  Varenr = items,
  POL = ports,
  KEEP.OUT.ATTRS = FALSE,
  stringsAsFactors = FALSE
)
sku_num <- as.integer(sub("^SKU-", "", historical$Varenr))
historical$Incoterms <- ifelse(
  historical$POL == "Ningbo" | sku_num %% 2 == 0, "FOB", "EXW"
)
historical$FreightRate <- ifelse(
  historical$POL == "Shanghai", 7 + sku_num / 2, 8 + sku_num / 2
)
historical$VolumePerUnit <- 0.15 + sku_num / 50
historical$UoMQuality <- ifelse(
  sku_num %% 4 == 0, "UNVERIFIED", "SYNTHETIC"
)

routes <- data.frame(
  POL = ports,
  TransitDays = c(31L, 33L),
  ForwardingAgent = c("Demo Forwarder A", "Demo Forwarder B"),
  DefaultIncoterms = c("FOB", "FOB"),
  RouteSurcharge = c(85, 95),
  stringsAsFactors = FALSE
)

write.csv(
  historical,
  file.path(out_dir, "historical.csv"),
  row.names = FALSE,
  na = ""
)
write.csv(
  routes,
  file.path(out_dir, "logistics.csv"),
  row.names = FALSE,
  na = ""
)

cat("Created completely synthetic extracts in:", normalizePath(out_dir), "\n")
cat("Rows:", nrow(historical), "historical /", nrow(routes), "routes\n")
