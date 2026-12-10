###############################################################################
#  PURIFICAÇÃO DE AgNPs POR CENTRIFUGAÇÃO – COMPARAÇÃO KASVI × LABIOM
#  AgNPs verdes com extrato aquoso de folhas de jamelão (ponto ótimo, ótimo em
#  100 mL e pontos estendidos P2 e P3 – síntese 17/11/2026)
#
#  Programa de Pós-Graduação em Química – UFES
#  Responsável: Jane Schneider de Medeiros
#  Aplicação: Trabalho de Conclusão de Curso de Ana Júlia Barcellos Dias
#  Versão do script: 1.1 (25/11/2026 – condições da Labiom, lavagem e balanço de massa)
#
#  O QUE ESTE SCRIPT FAZ
#   1. Lê "Dados_Centrifugacao_Kasvi_Labiom_para_R.xlsx": espectros UV-Vis das
#      dispersões intactas (referências) e dos sobrenadantes/ressuspensas, o mapa
#      das amostras e os parâmetros das centrífugas.
#   2. Extrai Amax, lambda_max, FWHM e área de cada espectro (mesmo procedimento
#      do planejamento Box-Behnken) e normaliza Amax ao fator de diluição 71.
#   3. Calcula a fração de AgNPs que permanece no sobrenadante e a eficiência de
#      remoção de cada centrifugação, compara a minicentrífuga Kasvi (15 550 g,
#      45 min) com a centrífuga refrigerada da Labiom (Eppendorf 5804 R), avalia
#      1º × 2º sobrenadante e leituras com 50 µL × 25 µL.
#   4. Estima, pela lei de Stokes, o menor diâmetro de partícula que sedimenta
#      completamente em cada condição.
#   5. Salva figuras (600 dpi), tabelas em Excel e relatório completo em Word.
#
#  COMO USAR: cole o caminho da pasta no bloco 1 e clique em "Source" (RStudio).
#  Acentos trocados: File > Reopen with Encoding > UTF-8. Requer R >= 4.0.
###############################################################################


# =============================================================================
# 1. CONFIGURAÇÃO  >>>>>>>>>  EDITE APENAS ESTE BLOCO  <<<<<<<<<
# =============================================================================
pasta_trabalho <- r"(C:\Users\janeq\OneDrive\DOUTORADO - AgNPs - TCC\CCD BOX BEHNKEN\ANALISE R - CENTRIFUGACAO KASVI x LABIOM)"
arquivo_dados   <- "Dados_Centrifugacao_Kasvi_Labiom_para_R.xlsx"
formatos_figura <- c("jpg", "png")      # "jpg", "png", "tiff"
resolucao_dpi   <- 600
# =============================================================================


# -----------------------------------------------------------------------------
# 2. PACOTES E PASTAS
# -----------------------------------------------------------------------------
pacotes <- c("readxl", "ggplot2", "writexl", "officer")
faltando <- pacotes[!vapply(pacotes, requireNamespace, logical(1), quietly = TRUE)]
if (length(faltando) > 0) install.packages(faltando, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages({ library(readxl); library(ggplot2); library(writexl); library(officer) })
if (!dir.exists(pasta_trabalho)) {
  if (interactive() && requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable()) {
    pasta_trabalho <- rstudioapi::selectDirectory("Selecione a pasta com a planilha de dados")
  } else if (.Platform$OS.type == "windows" && interactive()) pasta_trabalho <- utils::choose.dir(caption = "Selecione a pasta com a planilha de dados")
}
caminho_dados <- file.path(pasta_trabalho, arquivo_dados)
if (!file.exists(caminho_dados)) stop("Planilha não encontrada em: ", caminho_dados, "\nConfira o caminho no bloco 1.")
pasta_saida <- file.path(pasta_trabalho, paste0("Resultados_Centrifugacao_", format(Sys.Date(), "%Y-%m-%d")))
pasta_fig <- file.path(pasta_saida, "Figuras"); pasta_tab <- file.path(pasta_saida, "Tabelas")
dir.create(pasta_fig, recursive = TRUE, showWarnings = FALSE); dir.create(pasta_tab, recursive = TRUE, showWarnings = FALSE)

virg <- function(x) ifelse(is.na(x), NA, format(x, decimal.mark = ",", trim = TRUE, drop0trailing = TRUE))
scale_x_continuous <- function(..., labels = virg) ggplot2::scale_x_continuous(..., labels = labels)
scale_y_continuous <- function(..., labels = virg) ggplot2::scale_y_continuous(..., labels = labels)
sp  <- function(fmt, ...) gsub("(\\d)\\.(\\d)", "\\1,\\2", sprintf(fmt, ...))
fmt <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")
fmtp <- function(p) ifelse(is.na(p), "", ifelse(p < 1e-4, "< 0,0001", fmt(p, 4)))
fmtpe <- function(p) ifelse(is.na(p), "n.d.", ifelse(p < 1e-4, "< 0,0001", paste("=", fmt(p, 4))))


# -----------------------------------------------------------------------------
# 3. LEITURA DOS DADOS
# -----------------------------------------------------------------------------
esp <- as.data.frame(read_excel(caminho_dados, sheet = "Espectros")); esp <- esp[order(esp$lambda_nm), ]
am  <- as.data.frame(read_excel(caminho_dados, sheet = "Amostras"))
cz  <- as.data.frame(read_excel(caminho_dados, sheet = "Centrifugas", col_types = "text"))
par_tab <- as.data.frame(read_excel(caminho_dados, sheet = "Parametros"))
P <- setNames(as.list(par_tab$Valor), par_tab$Parametro)
num <- function(x) suppressWarnings(as.numeric(gsub(",", ".", x)))
excluidas <- subset(am, Incluir == 0)
am <- subset(am, Incluir == 1)
cat("\nEspectros:", ncol(esp) - 1, "| incluídos:", nrow(am), "| excluídos:", nrow(excluidas), "\n")


# -----------------------------------------------------------------------------
# 4. EXTRAÇÃO DOS PARÂMETROS (mesmo procedimento do Box-Behnken)
# -----------------------------------------------------------------------------
#  linha de base = média 650–690 nm (700 nm excluído); Amax = máximo corrigido em
#  350–600 nm; lambda_max = posição; FWHM por interpolação linear em Amax/2;
#  área 350–550 nm. Amax normalizada = Amax × FD / 71 (mesma escala da leitura
#  50 µL + 3,50 mL), permitindo comparar leituras com 50 µL e 25 µL.
extrair <- function(lam, A) {
  A <- as.numeric(A); base <- mean(A[lam >= P$base_min_nm & lam <= P$base_max_nm]); Ac <- A - base
  jan <- which(lam >= P$busca_min_nm & lam <= P$busca_max_nm); im <- jan[which.max(Ac[jan])]
  am_ <- Ac[im]; meia <- am_ / 2
  l <- im; while (l > 1 && Ac[l] > meia) l <- l - 1
  r <- im; while (r < length(Ac) && Ac[r] > meia) r <- r + 1
  le <- if (Ac[l] <= meia) approx(Ac[c(l, l + 1)], lam[c(l, l + 1)], xout = meia)$y else NA
  ld <- if (Ac[r] <= meia) approx(Ac[c(r, r - 1)], lam[c(r, r - 1)], xout = meia)$y else NA
  ia <- which(lam >= P$area_min_nm & lam <= P$area_max_nm)
  data.frame(Linha_base = base, Amax = am_, lambda_max_nm = lam[im], FWHM_nm = ld - le,
             Area_350_550 = sum(diff(lam[ia]) * (head(Ac[ia], -1) + tail(Ac[ia], -1)) / 2))
}
res <- cbind(am, do.call(rbind, lapply(am$ID, function(i) extrair(esp$lambda_nm, esp[[i]]))))
res$Amax_norm <- res$Amax * res$FD / P$FD_padrao


# -----------------------------------------------------------------------------
# 5. FRAÇÃO REMANESCENTE NO SOBRENADANTE E EFICIÊNCIA DE REMOÇÃO
# -----------------------------------------------------------------------------
ref <- res[, c("ID", "Amax_norm", "lambda_max_nm", "FWHM_nm")]; names(ref) <- c("Referencia_ID", "Amax_ref_norm", "lambda_ref", "FWHM_ref")
fr <- merge(subset(res, !is.na(Referencia_ID) & Referencia_ID != ""), ref, by = "Referencia_ID", sort = FALSE)
fr$Fracao_remanescente_pct <- 100 * fr$Amax_norm / fr$Amax_ref_norm
fr$Remocao_pct <- 100 - fr$Fracao_remanescente_pct
#  Fração da MASSA original: concentração relativa × (volume da fase / volume original).
#  1ª lavagem na Kasvi (2º sobrenadante): precipitado + 1,0 mL de água (amostra = 1,90 mL) → fator 1,0/1,90.
if (!"Fator_volume" %in% names(fr)) fr$Fator_volume <- 1
fr$Fator_volume[is.na(fr$Fator_volume)] <- 1
fr$Fracao_massa_pct <- fr$Fracao_remanescente_pct * fr$Fator_volume
fr$Delta_lambda_nm <- fr$lambda_max_nm - fr$lambda_ref
fr$Delta_FWHM_nm <- fr$FWHM_nm - fr$FWHM_ref
fr <- fr[order(fr$Amostra, fr$Centrifuga, fr$Etapa, -fr$Volume_leitura_uL), ]
sob <- subset(fr, grepl("sobrenadante", Etapa))

# Dispersões intactas (exclui PO100M, material que já havia passado pela Labiom), 1º sobrenadante, leitura 50 µL
s1 <- subset(sob, Etapa == "1º sobrenadante" & Volume_leitura_uL == 50 & Amostra != "PO100M")
kas <- s1$Fracao_remanescente_pct[s1$Centrifuga == "Kasvi"]; lab <- s1$Fracao_remanescente_pct[s1$Centrifuga == "Labiom"]
welch <- if (length(kas) >= 2 && length(lab) >= 2) t.test(kas, lab) else NULL
s2 <- subset(sob, Etapa == "2º sobrenadante" & Amostra != "PO100M")
po <- subset(sob, Amostra == "PO100M")

# Consistência 50 µL × 25 µL (mesma amostra e etapa)
c25 <- merge(subset(sob, Volume_leitura_uL == 50, c(Amostra, Centrifuga, Etapa, Fracao_remanescente_pct)),
             subset(sob, Volume_leitura_uL == 25, c(Amostra, Centrifuga, Etapa, Fracao_remanescente_pct)),
             by = c("Amostra", "Centrifuga", "Etapa"), suffixes = c("_50uL", "_25uL"))
c25$Diferenca_pp <- c25$Fracao_remanescente_pct_25uL - c25$Fracao_remanescente_pct_50uL

# Balanço de massa (leitura 50 µL): Kasvi – retido = 100 − 1º sobr. − 1ª lavagem; Labiom – fechamento = sobr. + ressuspensa
f50 <- subset(fr, Volume_leitura_uL == 50)
pega <- function(a, cc, et) { v <- f50$Fracao_massa_pct[f50$Amostra == a & f50$Centrifuga == cc & f50$Etapa == et]; if (length(v)) v[1] else NA }
grp <- unique(f50[, c("Amostra", "Centrifuga")])
bal <- do.call(rbind, lapply(seq_len(nrow(grp)), function(i) { a <- grp$Amostra[i]; cc <- grp$Centrifuga[i]
  S1 <- pega(a, cc, "1º sobrenadante"); S2 <- pega(a, cc, "2º sobrenadante"); Rr <- pega(a, cc, "Ressuspensa")
  data.frame(Amostra = a, Centrifuga = cc, Sobrenadante_1_pct = S1, Lavagem_1_pct = S2, Ressuspensa_pct = Rr,
             Retido_precipitado_pct = if (!is.na(Rr)) Rr else 100 - S1 - ifelse(is.na(S2), 0, S2),
             Fechamento_S_mais_R_pct = if (!is.na(Rr)) S1 + Rr else NA) }))
bal <- bal[order(bal$Centrifuga, bal$Amostra), ]
# Verificação do PO100M: precipitados de 3 tubos (3 × 25 mL) ressuspensos em 3 × 15 mL
aR <- res$Amax_norm[res$ID == "OT100_R_Labiom"]; aP <- res$Amax_norm[res$ID == "PO100M_ref_50"]
po_esp <- if (length(aR) && length(aP)) aR * 75 / 45 else NA
po_ok <- if (!is.na(po_esp)) 100 * aP / po_esp else NA

# Lei de Stokes: menor diâmetro que sedimenta todo o caminho L no tempo t
#  v = d²·Δρ·(g·9,81)/(18·η)  →  d_min = sqrt(18·η·L / (Δρ·g·9,81·t))
gp <- function(col, nome) num(cz[[col]][cz$Parametro == nome])
stokes <- do.call(rbind, lapply(c("Kasvi", "Labiom"), function(cc) {
  g <- gp(cc, "Forca_g"); t <- gp(cc, "Tempo_min"); eta <- gp(cc, "Viscosidade_mPa_s")
  D <- gp(cc, "Diametro_interno_tubo_cm"); ang <- gp(cc, "Angulo_rotor_graus")
  #  rotor de ângulo fixo: a partícula percorre o caminho radial até a parede externa, L ≈ D/cos(ângulo)
  L <- if (!is.na(D) && !is.na(ang)) D / cos(ang * pi / 180) else gp(cc, "Caminho_sedimentacao_cm")
  dr <- gp(cc, "Densidade_particula_g_cm3") - gp(cc, "Densidade_meio_g_cm3")
  d <- if (any(is.na(c(g, t, L, eta, dr)))) NA else 1e9 * sqrt(18 * eta * 1e-3 * L / 100 / (dr * 1000 * g * 9.81 * t * 60))
  data.frame(Centrifuga = cc, Equipamento = cz[[cc]][cz$Parametro == "Equipamento"], Forca_g = g, Tempo_min = t, Caminho_cm = L,
             Temperatura_C = gp(cc, "Temperatura_C"), Viscosidade_mPa_s = eta, d_min_nm = d)
}))
#  índice η·L/(g·t): quanto maior, mais difícil sedimentar; tempo que a Labiom precisaria para igualar a Kasvi
ik <- with(stokes[stokes$Centrifuga == "Kasvi", ], Viscosidade_mPa_s * Caminho_cm / Forca_g)
il <- with(stokes[stokes$Centrifuga == "Labiom", ], Viscosidade_mPa_s * Caminho_cm / Forca_g)
t_eq <- stokes$Tempo_min[stokes$Centrifuga == "Kasvi"] * il / ik
t_eq25 <- t_eq * 0.89 / stokes$Viscosidade_mPa_s[stokes$Centrifuga == "Labiom"]
cat(sp("1º sobrenadante (dispersões intactas): Kasvi %.1f %% × Labiom %.1f %% remanescente\n", mean(kas), mean(lab)))


# -----------------------------------------------------------------------------
# 6. FIGURAS
# -----------------------------------------------------------------------------
theme_set(theme_bw(base_size = 12) + theme(panel.grid.minor = element_blank()))
lista_fig <- list()
salvar_gg <- function(p, nome, larg = 17, alt = 11, legenda = "") {
  for (f in formatos_figura) {
    arq <- file.path(pasta_fig, paste0(nome, ".", f))
    if (f %in% c("jpg", "jpeg")) ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "jpeg", quality = 100)
    if (f == "png")  ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "png")
    if (f == "tiff") ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "tiff", compression = "lzw")
  }
  lista_fig[[length(lista_fig) + 1]] <<- list(nome = nome, larg = larg, alt = alt, legenda = legenda)
}
cores_c <- c("Kasvi" = "#548235", "Labiom" = "#c55a11", "—" = "#1f4e79")
ord_am <- c("OT1", "PE2", "PE3", "OT2", "OT3", "OT100", "PO100M")
rot_am <- c(OT1 = "OT1", PE2 = "PE2", PE3 = "PE3", OT2 = "OT2", OT3 = "OT3", OT100 = "OT 100 mL", PO100M = "OT100 reunido*")
rot_et <- function(x) ifelse(x == "1º sobrenadante", "1º sobr.", ifelse(x == "2º sobrenadante", "2º sobr.", ifelse(grepl("Referência", x), "Referência", x)))

# K01 – espectros por amostra (leitura 50 µL, escala normalizada)
lsp <- do.call(rbind, lapply(seq_len(nrow(res)), function(i) { r <- res[i, ]; if (r$Volume_leitura_uL != 50) return(NULL)
  ok <- esp$lambda_nm >= 300 & esp$lambda_nm <= 699
  data.frame(Amostra = r$Amostra, Curva = paste0(rot_et(r$Etapa), ifelse(r$Centrifuga == "—", "", paste0(" – ", r$Centrifuga))),
             lambda = esp$lambda_nm[ok], A = as.numeric(esp[[r$ID]][ok]) - r$Linha_base) }))
lsp$Amostra <- factor(rot_am[lsp$Amostra], levels = rot_am[ord_am])
p <- ggplot(lsp, aes(lambda, A, colour = Curva)) + geom_line(linewidth = 0.7) + facet_wrap(~ Amostra, ncol = 4, scales = "free_y") +
  scale_colour_manual(values = c("Referência" = "black", "1º sobr. – Kasvi" = "#548235", "2º sobr. – Kasvi" = "#a9d18e",
                                 "1º sobr. – Labiom" = "#c55a11", "Ressuspensa – Labiom" = "#7f6000"), name = NULL) +
  labs(x = "Comprimento de onda (nm)", y = "Absorbância corrigida (u.a.)") + theme(legend.position = "top", strip.text = element_text(size = 8)) + guides(colour = guide_legend(nrow = 2))
salvar_gg(p, "K01_Espectros_referencia_sobrenadantes", 18, 12, "Espectros (leitura 50 µL + 3,50 mL, linha de base subtraída) das dispersões de referência e dos sobrenadantes/ressuspensas em cada centrífuga.")

# K02 – fração remanescente no sobrenadante
sb <- subset(sob, Volume_leitura_uL == 50); sb$Amostra_f <- factor(rot_am[sb$Amostra], levels = rot_am[ord_am])
sb$Grupo <- paste(sb$Centrifuga, "–", sb$Etapa)
p <- ggplot(sb, aes(Amostra_f, Fracao_massa_pct, fill = Grupo)) + geom_col(position = position_dodge(0.85), width = 0.8) +
  geom_text(aes(label = fmt(Fracao_massa_pct, 0)), position = position_dodge(0.85), vjust = -0.3, size = 3) +
  scale_fill_manual(values = c("Kasvi – 1º sobrenadante" = "#548235", "Kasvi – 2º sobrenadante" = "#a9d18e", "Labiom – 1º sobrenadante" = "#c55a11"), name = NULL,
                    labels = c("Kasvi – 1º sobrenadante", "Kasvi – 1ª lavagem (2º sobr.)", "Labiom – 1º sobrenadante")) +
  scale_y_continuous(limits = c(0, 100), expand = expansion(mult = c(0, 0.05))) +
  labs(x = NULL, y = "AgNPs perdidas no sobrenadante (% da massa)", caption = "* PO100M: precipitados de 3 tubos de OT 100 mL (Labiom) ressuspensos em 3 × 15 mL e reunidos") + theme(legend.position = "top", axis.text.x = element_text(angle = 15, hjust = 1))
salvar_gg(p, "K02_Fracao_remanescente_sobrenadante", 18, 11, "Fração da massa de AgNPs que saiu no 1º sobrenadante e na 1ª lavagem (corrigida para 1,0 mL de água de lavagem); quanto menor, mais eficiente a sedimentação.")

# K07 – balanço de massa
lb <- do.call(rbind, lapply(seq_len(nrow(bal)), function(i) { b <- bal[i, ]
  data.frame(Amostra = b$Amostra, Centrifuga = b$Centrifuga,
             Fase = c("1º sobrenadante", "1ª lavagem", "Precipitado (retido/ressuspenso)"),
             v = c(b$Sobrenadante_1_pct, ifelse(is.na(b$Lavagem_1_pct), 0, b$Lavagem_1_pct), b$Retido_precipitado_pct)) }))
lb$Amostra_f <- factor(paste0(rot_am[lb$Amostra], "\n(", lb$Centrifuga, ")"), levels = unique(paste0(rot_am[ord_am], "\n(", rep(c("Kasvi", "Labiom"), each = length(ord_am)), ")")))
lb$Amostra_f <- droplevels(lb$Amostra_f)
lb$Fase <- factor(lb$Fase, levels = c("Precipitado (retido/ressuspenso)", "1ª lavagem", "1º sobrenadante"))
p <- ggplot(lb, aes(Amostra_f, v, fill = Fase)) + geom_col(width = 0.7) +
  geom_text(aes(label = ifelse(v >= 3, fmt(v, 0), "")), position = position_stack(vjust = 0.5), size = 3) +
  geom_hline(yintercept = 100, linetype = 2, colour = "grey40") +
  scale_fill_manual(values = c("Precipitado (retido/ressuspenso)" = "#1f4e79", "1ª lavagem" = "#a9d18e", "1º sobrenadante" = "#f4b183"), name = NULL) +
  labs(x = NULL, y = "% da massa de AgNPs da referência",
       caption = "Kasvi: precipitado = 100 − sobrenadante − lavagem (por diferença). Labiom: ressuspensa medida (soma ≈ 100 % confirma o balanço).") +
  theme(legend.position = "top", axis.text.x = element_text(size = 8), plot.caption = element_text(size = 7.5))
salvar_gg(p, "K07_Balanco_de_massa", 18, 11, "Balanço de massa da centrifugação: fração perdida no sobrenadante, na lavagem e retida no precipitado.")

# K03 – comparação Kasvi × Labiom (dispersões intactas, 1º sobrenadante)
s1 <- s1[order(s1$Centrifuga, s1$Fracao_remanescente_pct), ]; s1$y_rot <- s1$Fracao_remanescente_pct
for (i in seq_len(nrow(s1))[-1]) if (s1$Centrifuga[i] == s1$Centrifuga[i - 1] && s1$y_rot[i] - s1$y_rot[i - 1] < 4.5) s1$y_rot[i] <- s1$y_rot[i - 1] + 4.5
p <- ggplot(s1, aes(Centrifuga, Fracao_remanescente_pct, colour = Centrifuga)) +
  stat_summary(fun = mean, geom = "crossbar", width = 0.5, colour = "grey40") + geom_point(size = 3.5) +
  geom_text(aes(y = y_rot, label = rot_am[Amostra]), hjust = -0.35, size = 3, show.legend = FALSE) + scale_colour_manual(values = cores_c, guide = "none") +
  scale_y_continuous(limits = c(0, 100)) +
  labs(x = NULL, y = "Remanescente no 1º sobrenadante (%)",
       subtitle = if (!is.null(welch)) sp("Média: Kasvi %.1f %% × Labiom %.1f %%; Welch: p %s\n(amostras diferentes em cada centrífuga)", mean(kas), mean(lab), fmtpe(welch$p.value)) else NULL) +
  theme(plot.subtitle = element_text(size = 8.5))
salvar_gg(p, "K03_Kasvi_x_Labiom", 13, 11, "Comparação entre centrífugas: fração remanescente no 1º sobrenadante das dispersões intactas (leitura 50 µL).")

# K04 – espectros normalizados (forma da banda)
lsn <- do.call(rbind, lapply(split(lsp, interaction(lsp$Amostra, lsp$Curva, drop = TRUE)), function(d) { d$An <- d$A / max(d$A[d$lambda >= 350 & d$lambda <= 600]); d }))
p <- ggplot(subset(lsn, Amostra %in% rot_am[c("OT1", "PE2", "PE3", "OT100")]), aes(lambda, An, colour = Curva)) + geom_line(linewidth = 0.7) +
  facet_wrap(~ Amostra, ncol = 4) + coord_cartesian(xlim = c(330, 650), ylim = c(0, 1.05)) +
  scale_colour_manual(values = c("Referência" = "black", "1º sobr. – Kasvi" = "#548235", "2º sobr. – Kasvi" = "#a9d18e",
                                 "1º sobr. – Labiom" = "#c55a11", "Ressuspensa – Labiom" = "#7f6000"), name = NULL) +
  labs(x = "Comprimento de onda (nm)", y = "Absorbância normalizada (A/Amax)") + theme(legend.position = "top", strip.text = element_text(size = 8)) + guides(colour = guide_legend(nrow = 2))
salvar_gg(p, "K04_Forma_da_banda_normalizada", 18, 10, "Espectros normalizados pelo máximo: estreitamento da banda nos sobrenadantes (permanecem as partículas menores).")

# K05 – λmax e FWHM
lf <- rbind(data.frame(Amostra = sb$Amostra_f, Grupo = sb$Grupo, v = sb$Delta_FWHM_nm, Var = "ΔFWHM vs referência (nm)"),
            data.frame(Amostra = sb$Amostra_f, Grupo = sb$Grupo, v = sb$Delta_lambda_nm, Var = "Δλmax vs referência (nm)"))
p <- ggplot(lf, aes(Amostra, v, fill = Grupo)) + geom_col(position = position_dodge(0.85), width = 0.8) + geom_hline(yintercept = 0) +
  facet_wrap(~ Var, ncol = 1, scales = "free_y") +
  scale_fill_manual(values = c("Kasvi – 1º sobrenadante" = "#548235", "Kasvi – 2º sobrenadante" = "#a9d18e", "Labiom – 1º sobrenadante" = "#c55a11"), name = NULL) +
  labs(x = NULL, y = NULL) + theme(legend.position = "top", axis.text.x = element_text(angle = 15, hjust = 1))
salvar_gg(p, "K05_Variacao_lambda_FWHM", 17, 12, "Variação de FWHM e de λmax dos sobrenadantes em relação à dispersão de referência.")

# K06 – Stokes
st <- subset(stokes, !is.na(d_min_nm))
if (nrow(st) > 0) {
  p <- ggplot(st, aes(Centrifuga, d_min_nm, fill = Centrifuga)) + geom_col(width = 0.5) + geom_text(aes(label = paste(fmt(d_min_nm, 1), "nm")), vjust = -0.4) +
    scale_fill_manual(values = cores_c, guide = "none") + scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
    labs(x = NULL, y = "Diâmetro mínimo sedimentado (nm)", subtitle = sp("Lei de Stokes, prata maciça, rotor de ângulo fixo (L = D/cos θ)\nA Labiom precisaria de ~%.0f min (4 °C) para igualar a Kasvi", t_eq)) + theme(plot.subtitle = element_text(size = 8.5))
  salvar_gg(p, "K06_Stokes_diametro_minimo", 12, 10, "Menor diâmetro de AgNP que sedimenta em todo o caminho do tubo, estimado pela lei de Stokes.")
}


# -----------------------------------------------------------------------------
# 7. TABELAS EM EXCEL
# -----------------------------------------------------------------------------
arred <- function(df, d = 4) { df <- as.data.frame(df); for (k in names(df)) if (is.numeric(df[[k]])) df[[k]] <- round(df[[k]], d); df }
write_xlsx(list(Parametros_espectrais = arred(res), Fracao_remanescente = arred(fr), Comparacao_1o_sobrenadante = arred(s1),
                Consistencia_50_25uL = arred(c25), Balanco_massa = arred(bal), Stokes = arred(stokes), Excluidas = excluidas), file.path(pasta_tab, "Resultados_Centrifugacao.xlsx"))


# -----------------------------------------------------------------------------
# 8. RELATÓRIO EM WORD
# -----------------------------------------------------------------------------
tab_doc <- function(df, dig = 2) { df <- as.data.frame(df)
  for (k in names(df)) if (is.numeric(df[[k]])) { d <- if (all(abs(df[[k]] - round(df[[k]])) < 1e-9, na.rm = TRUE)) 0 else dig
    df[[k]] <- ifelse(is.na(df[[k]]), "", if (grepl("p_valor", k)) fmtp(df[[k]]) else fmt(df[[k]], d)) }
  names(df) <- gsub("_", " ", names(df)); df }
par_t <- function(doc, txt) body_add_par(doc, txt, style = "Normal")
legenda <- function(doc, txt) body_add_fpar(doc, fpar(ftext(txt, fp_text(italic = TRUE, font.size = 9)), fp_p = fp_par(text.align = "justify")))
kd <- stokes$d_min_nm[stokes$Centrifuga == "Kasvi"]; ld <- stokes$d_min_nm[stokes$Centrifuga == "Labiom"]

doc <- read_docx()
doc <- body_add_fpar(doc, fpar(ftext("Relatório – Purificação de AgNPs por centrifugação: minicentrífuga Kasvi × centrífuga refrigerada Labiom",
                                     fp_text(bold = TRUE, font.size = 15, color = "#1F4E79")), fp_p = fp_par(text.align = "center", padding.bottom = 6)))
doc <- par_t(doc, sp("Gerado automaticamente pelo script R em %s. Dados: %s.", format(Sys.time(), "%d/%m/%Y %H:%M"), arquivo_dados))

doc <- body_add_par(doc, "Ensaios", style = "heading 1")
doc <- par_t(doc, paste(
  "Amostras sintetizadas em 17/11/2026: ponto ótimo (OT1, OT2, OT3; pH 9,40; 5,90 mmol/L AgNO3; 575 mg/L EAG), ótimo em 100 mL (OT100) e pontos estendidos P2 e P3 (PE2, PE3).",
  "Labiom (Eppendorf 5804 R, rotor de ângulo fixo 45°, 15 000 g, 30 min, 4 °C, tubos Falcon de 50 mL): OT2 e OT3 (20 mL; precipitado ressuspenso em 20 mL, o volume de reação)",
  "e OT 100 mL dividido em 4 tubos de 25 mL – o 4º tubo foi ressuspenso em 25 mL (OT100, lido em 24/11) e os precipitados dos outros 3 foram ressuspensos em 15 mL cada e",
  "reunidos em um tubo de 50 mL (PO100M). Kasvi (minicentrífuga K14-1215P, 15 550 g, 45 min, microtubo de 2 mL com 1,90 mL de dispersão, 25/11): OT1, PE2, PE3 e PO100M –",
  "1º sobrenadante e 1ª lavagem (2º sobrenadante: precipitado + 1,0 mL de água ultrapura, agitado e recentrifugado). A Abs4 (sobrenadante Labiom do PO100M) foi tratada",
  "como recentrifugação do material reunido na Labiom."))
doc <- body_add_table(doc, tab_doc(stokes[, c("Centrifuga", "Equipamento", "Forca_g", "Tempo_min", "Temperatura_C", "Caminho_cm")]), style = "table_template")
doc <- legenda(doc, "Tabela 1. Condições de centrifugação (aba Centrifugas da planilha de entrada). Caminho = caminho radial de sedimentação no rotor de ângulo fixo, D/cos(ângulo).")
if (nrow(excluidas) > 0) doc <- par_t(doc, paste("Espectros excluídos:", paste(sp("%s (%s) – %s", excluidas$ID, excluidas$Scan, excluidas$Observacao), collapse = "; ")))

doc <- body_add_par(doc, "Obtenção e tratamento dos dados", style = "heading 1")
doc <- par_t(doc, paste(
  "Leituras UV-Vis com 50 µL (fator de diluição 71) ou 25 µL (FD 141) da amostra + 3,50 mL de água, cubeta de quartzo de 1 cm, 700–300 nm, branco de extrato.",
  "Parâmetros extraídos como no planejamento (linha de base 650–690 nm; Amax em 350–600 nm; FWHM por interpolação em Amax/2). Amax foi normalizada ao FD 71",
  "(Amax × FD/71) e a fração remanescente no sobrenadante foi calculada como Amax(sobrenadante)/Amax(referência) × 100, usando como referência a dispersão intacta",
  "(OT1, OT2, OT3, PE2 e PE3 lidos em 24/11; OT100 intacto lido em 25/11) ou, para PO100M, o próprio material reunido. Como a absorbância da banda plasmônica é",
  "proporcional à quantidade de AgNPs em suspensão (mantidos tamanho e forma), a remoção (100 − fração remanescente) estima a fração de partículas sedimentadas.",
  "Para a 1ª lavagem (1,0 mL), a fração da massa original é a fração de concentração × 1,0/1,90 (coluna Fator_volume)."))

doc <- body_add_par(doc, "Resultados", style = "heading 1")
doc <- body_add_table(doc, tab_doc(sob[, c("Amostra", "Centrifuga", "Etapa", "Volume_leitura_uL", "Amax_ref_norm", "Amax_norm", "Fracao_remanescente_pct", "Remocao_pct", "lambda_max_nm", "FWHM_nm", "Delta_FWHM_nm")], 2), style = "table_template")
doc <- legenda(doc, "Tabela 2. Fração remanescente no sobrenadante e eficiência de remoção.")
doc <- par_t(doc, sp(paste(
  "Dispersões intactas, 1º sobrenadante (leitura 50 µL): com a minicentrífuga Kasvi permaneceram em suspensão %s %% do sinal (%s), contra %s %% na centrífuga da Labiom (%s)%s.",
  "Ou seja, a Kasvi removeu em média %s %% das AgNPs, contra %s %% na Labiom. Na 1ª lavagem (2º sobrenadante, 1,0 mL) a Kasvi perdeu, em média, mais %s %% da massa original (%s)."),
  fmt(mean(kas), 1), paste(sp("%s %.0f %%", rot_am[s1$Amostra[s1$Centrifuga == "Kasvi"]], kas), collapse = "; "),
  fmt(mean(lab), 1), paste(sp("%s %.0f %%", rot_am[s1$Amostra[s1$Centrifuga == "Labiom"]], lab), collapse = "; "),
  if (!is.null(welch)) sp(" – teste t de Welch: t = %.2f; p %s", welch$statistic, fmtpe(welch$p.value)) else "",
  fmt(100 - mean(kas), 0), fmt(100 - mean(lab), 0), fmt(mean(s2$Fracao_massa_pct), 1),
  paste(sp("%s %.1f %%", rot_am[s2$Amostra], s2$Fracao_massa_pct), collapse = "; ")))
doc <- body_add_table(doc, tab_doc(bal, 1), style = "table_template")
doc <- legenda(doc, "Tabela 3. Balanço de massa (% da massa de AgNPs da referência; leitura 50 µL).")
bk <- subset(bal, Centrifuga == "Kasvi" & Amostra != "PO100M"); bl <- subset(bal, Centrifuga == "Labiom")
doc <- par_t(doc, sp(paste(
  "Balanço de massa: na Labiom, sobrenadante + ressuspensa fecharam em %s %% (média), o que valida a medida por absorbância e mostra que não houve perda ou agregação",
  "irreversível relevante; apenas %s %% das AgNPs foram recuperadas no precipitado. Na Kasvi, o precipitado lavado reteve %s %% (%s), calculado por diferença. Parte do",
  "sinal da lavagem provém do 1º sobrenadante que fica retido junto ao precipitado (volume residual não medido), de modo que a perda real na lavagem é menor que a calculada."),
  fmt(mean(bl$Fechamento_S_mais_R_pct), 0), fmt(mean(bl$Ressuspensa_pct), 0), fmt(mean(bk$Retido_precipitado_pct), 0),
  paste(sp("%s %.0f %%", rot_am[bk$Amostra], bk$Retido_precipitado_pct), collapse = "; ")))
if (!is.na(po_ok)) doc <- par_t(doc, sp(paste(
  "Verificação do PO100M: com a absorbância da ressuspensa do 4º tubo (%s, em 25 mL) e a concentração 75 mL → 45 mL, a absorbância esperada do material reunido é %s;",
  "a medida (Abs8) foi %s (%s %% do esperado). O PO100M é, portanto, o precipitado da Labiom ressuspenso, e o balanço é coerente."),
  fmt(aR, 3), fmt(po_esp, 3), fmt(aP, 3), fmt(po_ok, 0)))
if (nrow(po) > 0) doc <- par_t(doc, sp(paste(
  "No material OT 100 mL reunido (PO100M) – precipitado da Labiom ressuspenso – as duas centrífugas deixaram frações semelhantes no sobrenadante (%s, em concentração).",
  "Embora essas partículas já tenham sedimentado uma vez, cerca de 30 %% não voltaram a sedimentar: o precipitado arrasta partículas finas (e líquido) e a ressuspensão",
  "libera essa fração. Assim, ~25–30 %% do sinal parece corresponder a uma população fina que não sedimenta em nenhuma das duas condições, independentemente da centrífuga."),
  paste(sp("%s – %s: %.0f %%", po$Centrifuga, po$Etapa, po$Fracao_remanescente_pct), collapse = "; ")))
doc <- par_t(doc, sp(paste(
  "Forma da banda: os sobrenadantes têm banda mais estreita que a referência (ΔFWHM médio de %s nm) e λmax igual ou ligeiramente menor, o que confirma que permanecem em",
  "suspensão as partículas menores – a centrifugação fraciona por tamanho."), fmt(mean(sb$Delta_FWHM_nm), 1)))
if (nrow(c25) > 0) {
  doc <- body_add_table(doc, tab_doc(c25, 1), style = "table_template")
  doc <- legenda(doc, "Tabela 4. Consistência entre as leituras com 50 µL e 25 µL (fração remanescente, %).")
  doc <- par_t(doc, sp("As frações calculadas com 50 µL e 25 µL diferiram em no máximo %s pontos percentuais: nos sobrenadantes (A < 1) as duas diluições são equivalentes.", fmt(max(abs(c25$Diferenca_pp)), 1)))
}

doc <- body_add_par(doc, "Por que a minicentrífuga foi mais eficiente", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Pela lei de Stokes, a velocidade de sedimentação é v = d²·Δρ·a/(18·η) e o tempo para percorrer o caminho L é t = 18·η·L/(d²·Δρ·a). Em rotor de ângulo fixo, a partícula",
  "sedimenta até a parede externa do tubo, e L ≈ D/cos(ângulo). Com os parâmetros da Tabela 1, o menor diâmetro que sedimenta completamente é ~%s nm na Kasvi e ~%s nm na",
  "Labiom. A força g é praticamente a mesma; a diferença vem de três fatores que se multiplicam: (i) caminho radial ~%s vezes menor no microtubo; (ii) tempo 1,5 vez maior",
  "(45 × 30 min); (iii) refrigeração a 4 °C, que aumenta a viscosidade da água (1,57 × 0,89 mPa·s) e torna a sedimentação ~1,8 vez mais lenta. Para igualar a Kasvi, a",
  "Labiom precisaria de ~%s min a 4 °C (ou ~%s min a 25 °C). A camada orgânica do extrato reduz a densidade efetiva e a difusão browniana se opõe à sedimentação das menores",
  "partículas: os valores absolutos de d_min são estimativas mínimas, mas a comparação relativa é robusta."),
  fmt(kd, 0), fmt(ld, 0), fmt(stokes$Caminho_cm[2] / stokes$Caminho_cm[1], 1), fmt(t_eq, 0), fmt(t_eq25, 0)))
doc <- par_t(doc, paste(
  "Limitações e próximos passos: as amostras comparadas não são as mesmas em cada centrífuga (exceto PO100M) e há uma medida por condição. Para uma comparação conclusiva,",
  "dividir a mesma dispersão em alíquotas e centrifugar nas duas centrífugas, em triplicata; na Labiom, preferir 25 °C e tempo maior (ou menor volume por tubo);",
  "e acompanhar o precipitado ressuspenso por UV-Vis e DLS para verificar se a sedimentação mais intensa não provoca agregação irreversível."))

doc <- body_add_par(doc, "Figuras", style = "heading 1")
for (f in lista_fig) { w <- min(16, f$larg); h <- w * f$alt / f$larg
  doc <- body_add_img(doc, src = file.path(pasta_fig, paste0(f$nome, ".", formatos_figura[1])), width = w / 2.54, height = h / 2.54, style = "centered")
  doc <- legenda(doc, sp("Figura %s. %s", sub("_.*", "", f$nome), f$legenda)) }
doc <- body_add_par(doc, "Reprodutibilidade", style = "heading 1")
doc <- par_t(doc, paste("Análise executada com", R.version.string, "| pacotes:", paste(sprintf("%s %s", pacotes, sapply(pacotes, function(p) as.character(packageVersion(p)))), collapse = "; "), "."))
print(doc, target = file.path(pasta_saida, "Relatorio_Centrifugacao_Kasvi_Labiom.docx"))

sink(file.path(pasta_saida, "Resumo_console.txt")); print(res); print(fr); print(c25); print(bal); print(stokes); cat("t_eq Labiom (min):", t_eq, "\n"); if (!is.null(welch)) print(welch); print(sessionInfo()); sink()
cat("\n=====================================================================\n")
cat("CONCLUÍDO. Resultados em:\n", pasta_saida, "\n - Relatorio_Centrifugacao_Kasvi_Labiom.docx\n - Tabelas/Resultados_Centrifugacao.xlsx\n - Figuras/ (", length(lista_fig), " figuras)\n", sep = "")
cat("=====================================================================\n")
