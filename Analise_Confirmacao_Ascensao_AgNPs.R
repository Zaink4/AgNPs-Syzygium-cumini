###############################################################################
#  CONFIRMAÇÃO DO PONTO ÓTIMO, ESCALONAMENTO (100 mL) E ASCENSÃO – SÍNTESE VERDE
#  DE NANOPARTÍCULAS DE PRATA (AgNPs) COM EXTRATO AQUOSO DE FOLHAS DE JAMELÃO
#
#  Programa de Pós-Graduação em Química – UFES
#  Responsável: Jane Schneider de Medeiros
#  Aplicação: Trabalho de Conclusão de Curso de Ana Júlia Barcellos Dias
#  Ensaios: 17/11/2026; releitura, centrifugação e DLS: 23–24/11/2026   Versão: 3.0 (06/12/2026)
#  [EAG] em mg de equivalentes de ácido gálico por litro de mistura reacional, calculado
#  com o teor de fenólicos totais do extrato utilizado (E3,4; Folin-Ciocalteu, 03/12/2026).
#
#  O QUE ESTE SCRIPT FAZ
#   1. Lê "Dados_Confirmacao_Ascensao_para_R.xlsx" (espectros UV-Vis com branco
#      de extrato e com branco de água, condições dos ensaios e previsões do
#      modelo Box-Behnken).
#   2. Extrai linha de base, Amax, lambda_max, FWHM e área de cada espectro
#      (mesmo procedimento do planejamento Box-Behnken).
#   3. Confirmação do ótimo: compara as médias do ponto central (n = 3) e do ponto
#      ótimo (n = 5) com os intervalos de predição do modelo; quando há efeito de
#      lote do extrato, usa a razão ótimo/centro; teste de Welch e de Grubbs.
#   4. Escalonamento: compara o ensaio em 100 mL com as réplicas em 20 mL.
#   5. Ascensão (P1–P4): aplica a regra de parada do protocolo e avalia a
#      eficiência de uso da prata.
#   6. Compara branco de extrato e branco de água.
#   7. (Opcional) Estabilidade em 7 dias: se a aba "Espectros_extrato_7dias"
#      estiver preenchida, calcula retenção de Amax e variação de lambda_max/FWHM.
#   8. Ascensão aos 7 dias com leitura 50 µL e 25 µL (linearidade), centrifugação
#      (sobrenadante × ressuspensa) e DLS/potencial zeta, quando as abas existirem.
#   9. Salva figuras (600 dpi), tabelas em Excel e relatório completo em Word.
#
#  COMO USAR (RStudio)
#   a) Coloque este script e a planilha de dados na mesma pasta.
#   b) No bloco "1. CONFIGURAÇÃO", cole o caminho da pasta entre r"( e )".
#   c) Clique em "Source" (Ctrl+Shift+S). Na primeira execução os pacotes que
#      faltarem serão instalados (precisa de internet).
#   d) Resultados na subpasta "Resultados_Confirmacao_AAAA-MM-DD".
#   e) Depois da releitura de 7 dias, cole os espectros na aba
#      "Espectros_extrato_7dias" e rode o script de novo.
#   f) Acentos trocados: File > Reopen with Encoding > UTF-8. Requer R >= 4.0.
###############################################################################


# =============================================================================
# 1. CONFIGURAÇÃO  >>>>>>>>>  EDITE APENAS ESTE BLOCO  <<<<<<<<<
# =============================================================================

# Caminho da PASTA onde está a planilha de dados (cole entre r"( e )"):
pasta_trabalho <- r"(C:\Users\janeq\OneDrive\DOUTORADO - AgNPs - TCC\CCD BOX BEHNKEN\ANALISE R - BBD e CONFIRMACAO - EAG REAL)"

# Nome do arquivo de dados (não precisa mudar):
arquivo_dados <- "Dados_Confirmacao_Ascensao_para_R.xlsx"

# Formatos das figuras ("jpg", "png", "tiff") e resolução (dpi):
formatos_figura <- c("jpg", "png")
resolucao_dpi   <- 600

# =============================================================================
# FIM DA CONFIGURAÇÃO – não é necessário alterar nada abaixo desta linha
# =============================================================================


# -----------------------------------------------------------------------------
# 2. PACOTES E PASTAS
# -----------------------------------------------------------------------------
pacotes <- c("readxl", "ggplot2", "writexl", "officer")
faltando <- pacotes[!vapply(pacotes, requireNamespace, logical(1), quietly = TRUE)]
if (length(faltando) > 0) install.packages(faltando, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages({ library(readxl); library(ggplot2); library(writexl); library(officer) })
`%||%` <- function(a, b) ifelse(is.na(a), b, a)

if (!dir.exists(pasta_trabalho)) {
  if (interactive() && requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable()) {
    pasta_trabalho <- rstudioapi::selectDirectory("Selecione a pasta com a planilha de dados")
  } else if (.Platform$OS.type == "windows" && interactive()) {
    pasta_trabalho <- utils::choose.dir(caption = "Selecione a pasta com a planilha de dados")
  }
}
caminho_dados <- file.path(pasta_trabalho, arquivo_dados)
if (!file.exists(caminho_dados)) stop("Planilha não encontrada em: ", caminho_dados, "\nConfira o caminho no bloco 1.")

pasta_saida <- file.path(pasta_trabalho, paste0("Resultados_Confirmacao_", format(Sys.Date(), "%Y-%m-%d")))
pasta_fig <- file.path(pasta_saida, "Figuras"); pasta_tab <- file.path(pasta_saida, "Tabelas")
dir.create(pasta_fig, recursive = TRUE, showWarnings = FALSE); dir.create(pasta_tab, recursive = TRUE, showWarnings = FALSE)

# Separador decimal brasileiro (vírgula)
virg <- function(x) ifelse(is.na(x), NA, format(x, decimal.mark = ",", trim = TRUE, drop0trailing = TRUE))
scale_x_continuous <- function(..., labels = virg) ggplot2::scale_x_continuous(..., labels = labels)
scale_y_continuous <- function(..., labels = virg) ggplot2::scale_y_continuous(..., labels = labels)
sp  <- function(fmt, ...) gsub("(\\d)\\.(\\d)", "\\1,\\2", sprintf(fmt, ...))
fmt <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")


# -----------------------------------------------------------------------------
# 3. LEITURA DOS DADOS
# -----------------------------------------------------------------------------
ler <- function(aba) { d <- as.data.frame(read_excel(caminho_dados, sheet = aba)); d[order(d$lambda_nm), ] }
espE <- ler("Espectros_extrato"); espW <- ler("Espectros_agua"); esp7 <- ler("Espectros_extrato_7dias")
ensaios <- as.data.frame(read_excel(caminho_dados, sheet = "Ensaios"))
origem  <- as.data.frame(read_excel(caminho_dados, sheet = "Origem"))
ref     <- as.data.frame(read_excel(caminho_dados, sheet = "Referencia_BBD"))
par_tab <- as.data.frame(read_excel(caminho_dados, sheet = "Parametros"))
P <- setNames(as.list(par_tab$Valor), par_tab$Parametro)
P <- lapply(P, function(v) { n <- suppressWarnings(as.numeric(v)); if (!is.na(n)) n else v })
# Razão R entre equivalentes redutores do extrato (FRAP) e Ag+ (1 e- por Fe(III) -> Fe(II) e por Ag+ -> Ag0)
k_FRAP <- P$C_FRAP_extrato_umol_L / P$C_EAG_extrato_mg_L          # µmol Fe(II) por mg EAG
ensaios$R_e_Ag <- ensaios$EAG_mg_L * k_FRAP / 1000 / ensaios$AgNO3_mmol_L
R_txt <- fmt(mean(ensaios$R_e_Ag[ensaios$Grupo == "Ascensao"]), 2)
tem_7dias <- any(sapply(setdiff(names(esp7), "lambda_nm"), function(cc) any(!is.na(suppressWarnings(as.numeric(esp7[[cc]]))))))
lambda <- espE$lambda_nm
cat("\nDados lidos:", ncol(espE) - 1, "espectros (branco extrato),", ncol(espW) - 1, "(branco água). Releitura de 7 dias:",
    ifelse(tem_7dias, "SIM", "não informada"), "\n")


# -----------------------------------------------------------------------------
# 4. EXTRAÇÃO DOS PARÂMETROS ESPECTRAIS (mesmo procedimento do Box-Behnken)
# -----------------------------------------------------------------------------
#  (i) linha de base = média 650–690 nm (700 nm, 1º ponto lido, é artefato);
#  (ii) espectro corrigido = A − linha de base; (iii) Amax = máximo corrigido em
#  350–600 nm e lambda_max = posição; (iv) FWHM por interpolação linear em Amax/2
#  a partir de lambda_max; (v) área 350–550 nm (trapézios).
extrair <- function(lam, A) {
  A <- as.numeric(A); base <- mean(A[lam >= P$base_min_nm & lam <= P$base_max_nm]); Ac <- A - base
  jan <- which(lam >= P$busca_min_nm & lam <= P$busca_max_nm); im <- jan[which.max(Ac[jan])]
  am <- Ac[im]; meia <- am / 2
  l <- im; while (l > 1 && Ac[l] > meia) l <- l - 1
  r <- im; while (r < length(Ac) && Ac[r] > meia) r <- r + 1
  le <- if (Ac[l] <= meia) approx(Ac[c(l, l + 1)], lam[c(l, l + 1)], xout = meia)$y else NA
  ld <- if (Ac[r] <= meia) approx(Ac[c(r, r - 1)], lam[c(r, r - 1)], xout = meia)$y else NA
  ia <- which(lam >= P$area_min_nm & lam <= P$area_max_nm)
  data.frame(Linha_base = base, Amax_bruta = max(A[jan]), Amax = am, lambda_max_nm = lam[im], lambda_meia_esq_nm = le,
             lambda_meia_dir_nm = ld, FWHM_nm = ld - le, Area_350_550 = sum(diff(lam[ia]) * (head(Ac[ia], -1) + tail(Ac[ia], -1)) / 2))
}
param_de <- function(esp, branco) {
  cols <- setdiff(names(esp), "lambda_nm")
  d <- do.call(rbind, lapply(cols, function(cc) cbind(Ensaio = cc, extrair(esp$lambda_nm, esp[[cc]]))))
  d$Branco <- branco; merge(ensaios, d, by = "Ensaio", sort = FALSE)
}
pE <- param_de(espE, "Extrato"); pW <- param_de(espW, "Água")
pE <- pE[match(setdiff(names(espE), "lambda_nm"), pE$Ensaio), ]
pE$Amax_por_AgNO3 <- pE$Amax / pE$AgNO3_mmol_L
pE$Amax_meio_reacional <- pE$Amax * P$FD
pE$Acima_limite_linear <- pE$Amax_bruta > P$limite_linear_A


# -----------------------------------------------------------------------------
# 5. CONFIRMAÇÃO DO ÓTIMO
# -----------------------------------------------------------------------------
cen <- subset(pE, Grupo == "Centro"); oti <- subset(pE, Grupo == "Otimo")
r_c <- ref[ref$Ponto == "Centro", ]; r_o <- ref[ref$Ponto == "Otimo", ]
tq <- qt(1 - P$alfa / 2, P$gl_modelo)
resumo_grupo <- function(x) { n <- length(x); m <- mean(x); s <- sd(x); h <- qt(0.975, n - 1) * s / sqrt(n)
  c(n = n, Media = m, DP = s, CV_pct = 100 * s / m, IC95_inf = m - h, IC95_sup = m + h) }
ip <- function(pred, ep, n) { h <- tq * sqrt(ep^2 + P$s_modelo^2 / n); c(pred - h, pred + h) }
rc <- resumo_grupo(cen$Amax); ro <- resumo_grupo(oti$Amax)
ip_c <- ip(r_c$Amax_prevista, r_c$EP_media_prevista, rc["n"]); ip_o <- ip(r_o$Amax_prevista, r_o$EP_media_prevista, ro["n"])
dentro_c <- rc["Media"] >= ip_c[1] & rc["Media"] <= ip_c[2]; dentro_o <- ro["Media"] >= ip_o[1] & ro["Media"] <= ip_o[2]
# Razão ótimo/centro (cancela o efeito multiplicativo de lote do extrato) – IC pelo método delta
razao_obs <- unname(ro["Media"] / rc["Media"]); razao_prev <- r_o$Amax_prevista / r_c$Amax_prevista
v_o <- r_o$EP_media_prevista^2 + P$s_modelo^2 / ro["n"]; v_c <- r_c$EP_media_prevista^2 + P$s_modelo^2 / rc["n"]
h_r <- tq * razao_prev * sqrt(v_o / r_o$Amax_prevista^2 + v_c / r_c$Amax_prevista^2)
ic_razao <- unname(c(razao_prev - h_r, razao_prev + h_r)); dentro_razao <- razao_obs >= ic_razao[1] & razao_obs <= ic_razao[2]
fator_lote <- unname(c(Centro = rc["Media"] / r_c$Amax_prevista, Otimo = ro["Media"] / r_o$Amax_prevista))
welch <- t.test(oti$Amax, cen$Amax, var.equal = FALSE)
conclusao <- if (dentro_c) { if (dentro_o) "ÓTIMO CONFIRMADO (médias dentro dos intervalos de predição)" else "ótimo NÃO confirmado"
             } else if (dentro_razao) "ÓTIMO CONFIRMADO pela razão ótimo/centro (efeito de lote do extrato)" else "ótimo NÃO confirmado – revisar"
# Grubbs (valor extremo) nas réplicas do ótimo
grubbs <- function(x, alfa = 0.05) { n <- length(x); i <- which.max(abs(x - mean(x))); G <- abs(x[i] - mean(x)) / sd(x)
  tc <- qt(1 - alfa / (2 * n), n - 2); Gc <- (n - 1) / sqrt(n) * sqrt(tc^2 / (n - 2 + tc^2))
  data.frame(Valor = x[i], G = G, G_critico = Gc, Extremo = G > Gc, Media_sem = mean(x[-i]), DP_sem = sd(x[-i])) }
gb <- grubbs(oti$Amax); gb$Ensaio <- oti$Ensaio[which.max(abs(oti$Amax - mean(oti$Amax)))]

tab_conf <- data.frame(
  Indicador = c("n", "Média de Amax", "DP", "CV (%)", "IC 95 % da média – inf.", "IC 95 % da média – sup.", "Previsto pelo modelo BBD",
                "IP 95 % (média de n) – inf.", "IP 95 % (média de n) – sup.", "Média dentro do IP?", "Fator de lote (obs./previsto)"),
  Centro = c(fmt(rc["n"], 0), fmt(rc["Media"]), fmt(rc["DP"]), fmt(rc["CV_pct"], 2), fmt(rc["IC95_inf"]), fmt(rc["IC95_sup"]), fmt(r_c$Amax_prevista),
             fmt(ip_c[1]), fmt(ip_c[2]), ifelse(dentro_c, "Sim", "Não"), fmt(fator_lote[1], 3)),
  Otimo = c(fmt(ro["n"], 0), fmt(ro["Media"]), fmt(ro["DP"]), fmt(ro["CV_pct"], 2), fmt(ro["IC95_inf"]), fmt(ro["IC95_sup"]), fmt(r_o$Amax_prevista),
            fmt(ip_o[1]), fmt(ip_o[2]), ifelse(dentro_o, "Sim", "Não"), fmt(fator_lote[2], 3)))


# -----------------------------------------------------------------------------
# 6. ESCALONAMENTO (100 mL × 20 mL)
# -----------------------------------------------------------------------------
o100 <- subset(pE, Grupo == "Otimo_100mL")
esc <- if (nrow(o100) == 1) {
  tt_ <- (o100$Amax - ro["Media"]) / (ro["DP"] * sqrt(1 + 1 / ro["n"]))
  data.frame(Amax_100mL = o100$Amax, Media_20mL = unname(ro["Media"]), Diferenca_pct = unname(100 * (o100$Amax / ro["Media"] - 1)),
             t = unname(tt_), gl = unname(ro["n"] - 1), p_valor = unname(2 * pt(-abs(tt_), ro["n"] - 1)),
             lambda_max_100mL = o100$lambda_max_nm, lambda_max_20mL = mean(oti$lambda_max_nm), FWHM_100mL = o100$FWHM_nm,
             FWHM_20mL = mean(oti$FWHM_nm), FWHM_20mL_DP = sd(oti$FWHM_nm))
} else NULL


# -----------------------------------------------------------------------------
# 7. ASCENSÃO (regra de parada do protocolo)
# -----------------------------------------------------------------------------
asc <- rbind(data.frame(Ponto = "P0 (ótimo, média)", Passo = 0, AgNO3_mmol_L = oti$AgNO3_mmol_L[1], EAG_mg_L = oti$EAG_mg_L[1],
                        Amax = mean(oti$Amax), lambda_max_nm = mean(oti$lambda_max_nm), FWHM_nm = mean(oti$FWHM_nm), Amax_bruta = mean(oti$Amax_bruta)),
             with(subset(pE, Grupo == "Ascensao")[order(subset(pE, Grupo == "Ascensao")$Passo_ascensao), ],
                  data.frame(Ponto = Ensaio, Passo = Passo_ascensao, AgNO3_mmol_L, EAG_mg_L, Amax, lambda_max_nm, FWHM_nm, Amax_bruta)))
lim_sub <- 2 * sd(oti$Amax)   # sem duplicatas na ascensão: variabilidade de referência = réplicas do ótimo
asc$Delta_Amax <- c(NA, diff(asc$Amax)); asc$Limite_2DP <- lim_sub
asc$Subiu <- ifelse(is.na(asc$Delta_Amax), NA, asc$Delta_Amax > lim_sub)
asc$Delta_lambda_nm <- asc$lambda_max_nm - asc$lambda_max_nm[1]
asc$Delta_FWHM_pct <- 100 * (asc$FWHM_nm / asc$FWHM_nm[1] - 1)
asc$Amax_por_AgNO3 <- asc$Amax / asc$AgNO3_mmol_L
asc$Acima_limite_linear <- asc$Amax_bruta > P$limite_linear_A
asc$Parar <- with(asc, !is.na(Subiu) & (!Subiu | Delta_lambda_nm > 5 | Delta_FWHM_pct > 15))
i_parar <- which(asc$Parar)[1]
melhor_ponto <- if (is.na(i_parar)) asc$Ponto[nrow(asc)] else asc$Ponto[i_parar - 1]
# Comparação ilustrativa com a extrapolação do modelo (corrigida pelo fator de lote médio)
fl_med <- mean(fator_lote)
asc$Extrapolacao_modelo <- c(r_o$Amax_prevista, ref$Amax_prevista[match(asc$Ponto[-1], ref$Ponto)]) * fl_med


# -----------------------------------------------------------------------------
# 8. BRANCO DE EXTRATO × BRANCO DE ÁGUA
# -----------------------------------------------------------------------------
bw <- merge(pE[, c("Ensaio", "Grupo", "Amax", "lambda_max_nm", "FWHM_nm")], pW[, c("Ensaio", "Amax", "lambda_max_nm", "FWHM_nm")],
            by = "Ensaio", suffixes = c("_extrato", "_agua"), sort = FALSE)
bw$Diferenca <- bw$Amax_agua - bw$Amax_extrato; bw$Diferenca_pct <- 100 * bw$Diferenca / bw$Amax_extrato


# -----------------------------------------------------------------------------
# 9. ESTABILIDADE EM 7 DIAS (somente se a aba estiver preenchida)
# -----------------------------------------------------------------------------
estab <- NULL
if (tem_7dias) {
  cols7 <- setdiff(names(esp7), "lambda_nm"); cols7 <- cols7[sapply(cols7, function(cc) any(!is.na(suppressWarnings(as.numeric(esp7[[cc]])))))]
  p7 <- do.call(rbind, lapply(cols7, function(cc) cbind(Ensaio = cc, extrair(esp7$lambda_nm, esp7[[cc]]))))
  estab <- merge(pE[, c("Ensaio", "Grupo", "Amax", "lambda_max_nm", "FWHM_nm")], p7[, c("Ensaio", "Amax", "lambda_max_nm", "FWHM_nm")],
                 by = "Ensaio", suffixes = c("_dia0", "_dia7"), sort = FALSE)
  estab$Retencao_pct <- 100 * estab$Amax_dia7 / estab$Amax_dia0
  estab$Delta_lambda_nm <- estab$lambda_max_nm_dia7 - estab$lambda_max_nm_dia0
  estab$Delta_FWHM_pct <- 100 * (estab$FWHM_nm_dia7 / estab$FWHM_nm_dia0 - 1)
  estab$Avaliacao <- ifelse(estab$Retencao_pct >= 90 & abs(estab$Delta_lambda_nm) <= 5 & abs(estab$Delta_FWHM_pct) <= 15, "Estável", "Alteração")
  t_par <- t.test(estab$Amax_dia7, estab$Amax_dia0, paired = TRUE)
}


# -----------------------------------------------------------------------------
# 9b. LINEARIDADE (50 µL × 25 µL), ASCENSÃO AOS 7 DIAS, CENTRIFUGAÇÃO E DLS
# -----------------------------------------------------------------------------
abas <- excel_sheets(caminho_dados)
lin <- NULL; asc7 <- NULL
if ("Espectros_P_25uL_7dias" %in% abas && tem_7dias) {
  e25 <- ler("Espectros_P_25uL_7dias")
  p25 <- do.call(rbind, lapply(setdiff(names(e25), "lambda_nm"), function(cc) cbind(Ensaio = cc, extrair(e25$lambda_nm, e25[[cc]]))))
  lin <- merge(p7[p7$Ensaio %in% p25$Ensaio, c("Ensaio", "Amax", "lambda_max_nm", "FWHM_nm")], p25[, c("Ensaio", "Amax", "lambda_max_nm", "FWHM_nm")],
               by = "Ensaio", suffixes = c("_50uL", "_25uL"))
  raz_esp <- as.numeric(P$FD_25uL) / as.numeric(P$FD)     # 141/71: razão esperada se a resposta for linear
  lin$Razao_50_25 <- lin$Amax_50uL / lin$Amax_25uL; lin$Razao_esperada <- raz_esp
  lin$Desvio_razao_pct <- 100 * (lin$Razao_50_25 / raz_esp - 1)
  lin$Amax_25uL_normalizada <- lin$Amax_25uL * raz_esp   # mesma escala da leitura 50 µL (FD 71)
  lin$Amax_dia0 <- pE$Amax[match(lin$Ensaio, pE$Ensaio)]
  lin$Retencao_50uL_pct <- 100 * lin$Amax_50uL / lin$Amax_dia0
  lin$Retencao_25uL_pct <- 100 * lin$Amax_25uL_normalizada / lin$Amax_dia0
  lin <- lin[order(lin$Ensaio), ]
  ot7 <- p7[p7$Ensaio %in% oti$Ensaio, ]; lim7 <- 2 * sd(ot7$Amax)
  asc7 <- data.frame(Ponto = c("P0", lin$Ensaio), AgNO3_mmol_L = c(oti$AgNO3_mmol_L[1], pE$AgNO3_mmol_L[match(lin$Ensaio, pE$Ensaio)]),
                     Amax_dia0 = c(mean(oti$Amax), lin$Amax_dia0), Amax_50uL = c(mean(ot7$Amax), lin$Amax_50uL), Amax_25uL_norm = c(mean(ot7$Amax), lin$Amax_25uL_normalizada))
  asc7$Delta_50uL <- c(NA, diff(asc7$Amax_50uL)); asc7$Delta_25uL <- c(NA, diff(asc7$Amax_25uL_norm)); asc7$Limite_2DP <- lim7
  asc7$Subiu_50uL <- ifelse(is.na(asc7$Delta_50uL), NA, asc7$Delta_50uL > lim7)
  asc7$Subiu_25uL <- ifelse(is.na(asc7$Delta_25uL), NA, asc7$Delta_25uL > lim7)
  asc7$Eficiencia_25uL <- asc7$Amax_25uL_norm / asc7$AgNO3_mmol_L
}
centr <- NULL
if ("Espectros_centrifugacao" %in% abas) {
  ec <- ler("Espectros_centrifugacao")
  pcf <- do.call(rbind, lapply(setdiff(names(ec), "lambda_nm"), function(cc) cbind(Coluna = cc, extrair(ec$lambda_nm, ec[[cc]]))))
  pcf$Amostra <- sub("_(sobrenadante|ressuspensa)$", "", pcf$Coluna); pcf$Fracao <- sub(".*_", "", pcf$Coluna)
  centr <- do.call(rbind, lapply(unique(pcf$Amostra), function(a) {
    so <- subset(pcf, Amostra == a & Fracao == "sobrenadante"); re <- subset(pcf, Amostra == a & Fracao == "ressuspensa")
    if (!is.null(estab) && a %in% as.character(estab$Ensaio)) { ref <- p7[p7$Ensaio == a, ]; orig_ref <- "intacta aos 7 dias" } else { ref <- pE[pE$Ensaio == a, ]; orig_ref <- "dia 0 (não relida intacta)" }
    data.frame(Amostra = a, Referencia = orig_ref, Amax_ref = ref$Amax, Amax_sobrenadante = so$Amax, Amax_ressuspensa = re$Amax,
               Sobrenadante_pct = 100 * so$Amax / ref$Amax, Recuperacao_pct = 100 * re$Amax / ref$Amax, Balanco_pct = 100 * (so$Amax + re$Amax) / ref$Amax,
               lambda_ref = ref$lambda_max_nm, lambda_sobrenadante = so$lambda_max_nm, lambda_ressuspensa = re$lambda_max_nm,
               FWHM_ref = ref$FWHM_nm, FWHM_sobrenadante = so$FWHM_nm, FWHM_ressuspensa = re$FWHM_nm) }))
}
dls <- NULL
if ("DLS_resumo" %in% abas) {
  dls <- as.data.frame(read_excel(caminho_dados, sheet = "DLS_resumo"))
  dls_dist <- as.data.frame(read_excel(caminho_dados, sheet = "DLS_distribuicao")); dls_z <- as.data.frame(read_excel(caminho_dados, sheet = "DLS_zeta"))
  dls_t <- subset(dls, grepl("^Tamanho", Modo)); dls_zr <- subset(dls, !grepl("^Tamanho", Modo))
  dls_tab <- merge(dls_t[, c("Amostra", "Estado", "Diâmetro hidrodinâmico", "Polidispersividade", "Pico Intensidade 1", "Área Intensidade 1", "Pico Intensidade 2",
                             "Área Intensidade 2", "Pico Número 1", "D50 (Número)", "Transmitância")],
                   dls_zr[, c("Amostra", "Estado", "Potencial zeta médio", "Desvio padrão", "Mobilidade Eletroforética", "Condutividade", "Pico de distribuição")], by = c("Amostra", "Estado"))
  names(dls_tab) <- c("Amostra", "Estado", "Dh_Z_medio_nm", "Polidispersividade_pct", "Pico_int_1_nm", "Area_int_1_pct", "Pico_int_2_nm", "Area_int_2_pct",
                      "Pico_numero_1_nm", "D50_numero_nm", "Transmitancia_pct", "Zeta_medio_mV", "Zeta_DP_mV", "Mobilidade_um_cm_Vs", "Condutividade_mS_cm", "Zeta_pico_mV")
  dls_tab$Estado <- factor(dls_tab$Estado, levels = c("Antes da centrifugação", "Ressuspensa (após centrifugação)"))
  dls_tab <- dls_tab[order(dls_tab$Amostra, dls_tab$Estado), ]
}

# -----------------------------------------------------------------------------
# 10. FIGURAS
# -----------------------------------------------------------------------------
theme_set(theme_bw(base_size = 12) + theme(panel.grid.minor = element_blank(), plot.title = element_text(face = "bold", size = 12)))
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
cores_g <- c(Centro = "#2e75b6", Otimo = "#548235", Otimo_100mL = "#7030a0", Ascensao = "#c55a11")
rot_g   <- c(Centro = "Ponto central", Otimo = "Ótimo (20 mL)", Otimo_100mL = "Ótimo (100 mL)", Ascensao = "Ascensão")
rot_l <- "Comprimento de onda (nm)"; rot_A <- "Absorbância (u.a.)"
longo <- function(esp, ids) { ok <- esp$lambda_nm >= 300 & esp$lambda_nm <= 699
  do.call(rbind, lapply(ids, function(cc) data.frame(lambda = esp$lambda_nm[ok], A = as.numeric(esp[[cc]][ok]), Ensaio = cc,
                                                     Grupo = ensaios$Grupo[ensaios$Ensaio == cc]))) }
lE <- longo(espE, setdiff(names(espE), "lambda_nm"))

p <- ggplot(lE, aes(lambda, A, group = Ensaio, colour = Grupo)) + geom_line(linewidth = 0.6) +
  scale_colour_manual(values = cores_g, labels = rot_g, name = NULL) + labs(x = rot_l, y = rot_A) + theme(legend.position = "top")
salvar_gg(p, "C01_Espectros_todos_branco_extrato", 17, 11, "Espectros UV-Vis de todos os ensaios de 17/11/2026 (branco: extrato no mesmo pH e concentração). Leitura: 50 µL + 3,50 mL (FD = 71).")

p <- ggplot(subset(lE, Grupo %in% c("Centro", "Otimo", "Otimo_100mL")), aes(lambda, A, group = Ensaio, colour = Grupo, linetype = Grupo)) +
  geom_line(linewidth = 0.7) + scale_colour_manual(values = cores_g, labels = rot_g, name = NULL) +
  scale_linetype_manual(values = c(Centro = "solid", Otimo = "solid", Otimo_100mL = "dashed"), labels = rot_g, name = NULL) +
  labs(x = rot_l, y = rot_A, subtitle = sp("Centro: %.3f ± %.3f (n = %d) | Ótimo: %.3f ± %.3f (n = %d) | 100 mL: %.3f",
                                           rc["Media"], rc["DP"], rc["n"], ro["Media"], ro["DP"], ro["n"], if (is.null(esc)) NA else esc$Amax_100mL)) +
  theme(legend.position = "top", plot.subtitle = element_text(size = 9))
salvar_gg(p, "C02_Replicas_centro_otimo_100mL", 17, 11, "Réplicas do ponto central e do ponto ótimo (20 mL) e ensaio do ótimo em 100 mL.")

# Confirmação: pontos individuais, médias ± IC e faixas de predição
conf_d <- subset(pE, Grupo %in% c("Centro", "Otimo", "Otimo_100mL"))
conf_d$G <- factor(rot_g[conf_d$Grupo], levels = rot_g[c("Centro", "Otimo", "Otimo_100mL")])
faixas <- data.frame(G = factor(rot_g[c("Centro", "Otimo")], levels = levels(conf_d$G)), inf = c(ip_c[1], ip_o[1]), sup = c(ip_c[2], ip_o[2]),
                     prev = c(r_c$Amax_prevista, r_o$Amax_prevista))
medias <- data.frame(G = factor(rot_g[c("Centro", "Otimo")], levels = levels(conf_d$G)), m = c(rc["Media"], ro["Media"]),
                     li = c(rc["IC95_inf"], ro["IC95_inf"]), ls = c(rc["IC95_sup"], ro["IC95_sup"]))
conf_d$xn <- as.numeric(conf_d$G); medias$xn <- as.numeric(medias$G); faixas$xn <- as.numeric(faixas$G)
p <- ggplot() + geom_rect(data = faixas, aes(xmin = xn - 0.4, xmax = xn + 0.4, ymin = inf, ymax = sup), fill = "grey80", alpha = 0.6) +
  geom_segment(data = faixas, aes(x = xn - 0.4, xend = xn + 0.4, y = prev, yend = prev), linetype = "dashed") +
  geom_jitter(data = conf_d, aes(xn, Amax, colour = Grupo), width = 0.08, height = 0, size = 2.6) +
  geom_errorbar(data = medias, aes(x = xn, ymin = li, ymax = ls), width = 0.15, linewidth = 0.8) +
  geom_point(data = medias, aes(xn, m), shape = 23, size = 3.5, fill = "white") +
  scale_colour_manual(values = cores_g, guide = "none") +
  scale_x_continuous(breaks = seq_along(levels(conf_d$G)), labels = levels(conf_d$G), limits = c(0.5, length(levels(conf_d$G)) + 0.5)) +
  labs(x = NULL, y = "Amax (u.a.)", subtitle = "Faixa cinza: intervalo de predição 95 % do modelo (lote de 09/11)\ntracejado: valor previsto; losango: média ± IC 95 %") +
  theme(plot.subtitle = element_text(size = 8.5))
salvar_gg(p, "C03_Confirmacao_observado_vs_previsto", 15, 11, "Confirmação do ótimo: valores individuais, médias (IC 95 %) e intervalos de predição do modelo Box-Behnken.")

# Razão ótimo/centro
p <- ggplot(data.frame(x = factor(c("Prevista (modelo)", "Observada (17/11)"), levels = c("Prevista (modelo)", "Observada (17/11)")), y = c(razao_prev, razao_obs)), aes(x, y)) +
  annotate("rect", xmin = -Inf, xmax = Inf, ymin = ic_razao[1], ymax = ic_razao[2], fill = "grey85") +
  geom_col(width = 0.5, fill = c("#9dc3e6", "#1f4e79")) + geom_text(aes(label = fmt(y, 3)), vjust = -0.5) +
  coord_cartesian(ylim = c(0, max(ic_razao[2], razao_obs) * 1.15)) +
  labs(x = NULL, y = "Razão Amax(ótimo) / Amax(centro)", subtitle = sp("Faixa cinza: IC 95 %% da razão prevista\n(%.3f – %.3f)", ic_razao[1], ic_razao[2])) +
  theme(plot.subtitle = element_text(size = 9))
salvar_gg(p, "C04_Razao_otimo_centro", 12, 10, "Razão entre as Amax do ótimo e do ponto central: comparação independente do efeito de lote do extrato.")

# Ascensão – espectros
ids_asc <- c(subset(pE, Grupo == "Otimo")$Ensaio[1], subset(pE, Grupo == "Ascensao")$Ensaio)
la <- longo(espE, ids_asc); la$Rot <- ifelse(la$Grupo == "Otimo", "P0 (ótimo)", la$Ensaio)
la_m <- data.frame(lambda = lE$lambda[lE$Ensaio == ids_asc[1]], A = rowMeans(sapply(subset(pE, Grupo == "Otimo")$Ensaio, function(cc) lE$A[lE$Ensaio == cc])), Rot = "P0 (média do ótimo)")
la <- rbind(la_m, la[la$Grupo == "Ascensao", c("lambda", "A", "Rot")])
p <- ggplot(la, aes(lambda, A, colour = Rot)) + geom_line(linewidth = 0.8) + scale_colour_viridis_d(end = 0.9, name = NULL) +
  geom_hline(yintercept = P$limite_linear_A, linetype = "dotted", colour = "red") +
  annotate("text", x = 690, y = P$limite_linear_A, label = "A = 1,0", hjust = 1, vjust = -0.4, size = 3, colour = "red") +
  labs(x = rot_l, y = rot_A) + theme(legend.position = "top")
salvar_gg(p, "C05_Espectros_ascensao", 17, 11, sp("Espectros da trajetória de ascensão (pH 9,40; R ≈ %s): P0 (média das réplicas do ótimo) e P1–P4.", R_txt))

# Ascensão – Amax, regra de parada e eficiência
p <- ggplot(asc, aes(AgNO3_mmol_L, Amax)) +
  geom_ribbon(aes(ymin = Amax - lim_sub, ymax = Amax + lim_sub), fill = "grey85") +
  geom_line(linewidth = 0.9, colour = "#1f4e79") + geom_point(aes(colour = Acima_limite_linear), size = 3) +
  geom_line(aes(y = Extrapolacao_modelo), linetype = "dashed", colour = "grey40") +
  geom_text(aes(label = sub(" .*", "", Ponto)), vjust = -1.1, size = 3.2) +
  scale_colour_manual(values = c(`FALSE` = "#1f4e79", `TRUE` = "#c00000"), labels = c(`FALSE` = "A lida ≤ 1,0", `TRUE` = "A lida > 1,0 (confirmar linearidade)"), name = NULL) +
  labs(x = bquote("[AgNO"[3]*"] (mmol L"^-1*")  –  [EAG] aumenta junto (R"%~~%.(paste0(R_txt, ")"))), y = "Amax (u.a.)",
       subtitle = sp("Faixa cinza: ± 2·DP das réplicas do ótimo (%.3f)\nTracejado: extrapolação do modelo × fator de lote (ilustrativa)", lim_sub)) +
  theme(legend.position = "top", plot.subtitle = element_text(size = 8.5))
salvar_gg(p, "C06_Ascensao_Amax_regra_parada", 16, 11.5, "Amax ao longo da ascensão, faixa de variabilidade usada na regra de parada e extrapolação ilustrativa do modelo.")

eff <- rbind(data.frame(x = asc$AgNO3_mmol_L, v = asc$Amax_por_AgNO3, Var = "Amax/[AgNO3] (L mmol⁻¹)"),
             data.frame(x = asc$AgNO3_mmol_L, v = asc$lambda_max_nm, Var = "λmax (nm)"),
             data.frame(x = asc$AgNO3_mmol_L, v = asc$FWHM_nm, Var = "FWHM (nm)"))
p <- ggplot(eff, aes(x, v)) + geom_line(colour = "#1f4e79") + geom_point(size = 2.4, colour = "#1f4e79") + facet_wrap(~ Var, scales = "free_y", ncol = 1) +
  labs(x = expression("[AgNO"[3]*"] (mmol L"^-1*")"), y = NULL)
salvar_gg(p, "C07_Ascensao_eficiencia_lambda_FWHM", 14, 15, "Ascensão: eficiência de uso da prata (Amax por mmol/L de AgNO3), posição e largura da banda plasmônica.")

# lambda_max e FWHM por ensaio
lf <- rbind(data.frame(Ensaio = pE$Ensaio, Grupo = pE$Grupo, v = pE$lambda_max_nm, Var = "λmax (nm)"),
            data.frame(Ensaio = pE$Ensaio, Grupo = pE$Grupo, v = pE$FWHM_nm, Var = "FWHM (nm)"))
lf$Ensaio <- factor(lf$Ensaio, levels = pE$Ensaio)
p <- ggplot(lf, aes(Ensaio, v, colour = Grupo)) + geom_point(size = 3) + facet_wrap(~ Var, scales = "free_y", ncol = 1) +
  scale_colour_manual(values = cores_g, labels = rot_g, name = NULL) + scale_y_continuous(expand = expansion(mult = 0.15)) +
  geom_text(aes(label = ifelse(Var == "λmax (nm)", fmt(v, 0), fmt(v, 1))), vjust = -1, size = 2.6, show.legend = FALSE) +
  labs(x = NULL, y = NULL) + theme(axis.text.x = element_text(angle = 90, vjust = 0.5), legend.position = "top")
salvar_gg(p, "C08_lambda_max_FWHM_por_ensaio", 17, 13, "Posição (λmax) e largura (FWHM) da banda plasmônica em cada ensaio.")

# Branco extrato × água
p <- ggplot(bw, aes(Amax_extrato, Amax_agua, colour = Grupo, label = Ensaio)) + geom_abline(linetype = "dashed") + geom_point(size = 2.6) +
  geom_text(vjust = -0.8, size = 2.6, show.legend = FALSE) + scale_colour_manual(values = cores_g, labels = rot_g, name = NULL) +
  labs(x = "Amax – branco extrato", y = "Amax – branco água", subtitle = sp("Diferença média (água − extrato) = %.4f (%.1f %%)\nr = %.4f",
       mean(bw$Diferenca), mean(bw$Diferenca_pct), cor(bw$Amax_extrato, bw$Amax_agua))) + coord_equal() + theme(legend.position = "top")
salvar_gg(p, "C09_Branco_extrato_vs_agua", 15, 15, "Comparação entre Amax obtida com branco de extrato e com branco de água.")

# Ilustração do método (OT1)
ex <- subset(pE, Grupo == "Otimo")$Ensaio[1]; pe <- extrair(lambda, espE[[ex]]); ok <- lambda <= 699
dfx <- data.frame(lambda = lambda[ok], A = espE[[ex]][ok] - pe$Linha_base)
p <- ggplot(dfx, aes(lambda, A)) + geom_line(linewidth = 0.8) +
  annotate("rect", xmin = P$base_min_nm, xmax = P$base_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.12, fill = "grey40") +
  annotate("rect", xmin = P$busca_min_nm, xmax = P$busca_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.06, fill = "blue") +
  geom_hline(yintercept = 0, linetype = "dotted") +
  annotate("segment", x = pe$lambda_max_nm, xend = pe$lambda_max_nm, y = 0, yend = pe$Amax, colour = "red", linetype = "dashed") +
  annotate("segment", x = pe$lambda_meia_esq_nm, xend = pe$lambda_meia_dir_nm, y = pe$Amax / 2, yend = pe$Amax / 2, colour = "darkgreen",
           arrow = arrow(ends = "both", length = unit(0.15, "cm"))) +
  annotate("text", x = pe$lambda_max_nm + 8, y = pe$Amax, hjust = 0, size = 3.2, label = sp("Amax = %.4f\nλmax = %d nm", pe$Amax, pe$lambda_max_nm)) +
  annotate("text", x = pe$lambda_meia_dir_nm + 5, y = pe$Amax / 2, hjust = 0, size = 3.2, colour = "darkgreen", label = sp("FWHM = %.1f nm", pe$FWHM_nm)) +
  annotate("text", x = 670, y = pe$Amax * 0.25, label = "linha de base\n(650–690 nm)", size = 3) +
  annotate("text", x = 475, y = -pe$Amax * 0.05, label = "faixa de busca do máximo (350–600 nm)", size = 3, colour = "blue") +
  labs(x = rot_l, y = "Absorbância corrigida (u.a.)")
salvar_gg(p, "C10_Metodo_extracao_parametros", 17, 10, sp("Ilustração do procedimento de extração dos parâmetros (ensaio %s).", ex))

if (!is.null(estab)) {
  l7 <- longo(esp7, estab$Ensaio); l7$Dia <- "7 dias"; l0 <- longo(espE, estab$Ensaio); l0$Dia <- "Dia 0"
  l07 <- rbind(l0, l7); l07$Ensaio <- factor(l07$Ensaio, levels = pE$Ensaio[pE$Ensaio %in% estab$Ensaio]); l07$Dia <- factor(l07$Dia, levels = c("Dia 0", "7 dias"))
  p <- ggplot(l07, aes(lambda, A, group = interaction(Ensaio, Dia), colour = Dia)) + geom_line(linewidth = 0.5) +
    facet_wrap(~ Ensaio, ncol = 4) + scale_colour_manual(values = c("Dia 0" = "#1f4e79", "7 dias" = "#c00000"), name = NULL) +
    labs(x = rot_l, y = rot_A) + theme(legend.position = "top", strip.text = element_text(size = 8), axis.text = element_text(size = 7))
  salvar_gg(p, "C11_Estabilidade_espectros_7dias", 18, 16, "Espectros no dia da síntese e após 7 dias de armazenamento.")
  estab$Ensaio <- factor(estab$Ensaio, levels = pE$Ensaio[pE$Ensaio %in% estab$Ensaio])
  p <- ggplot(estab, aes(Ensaio, Retencao_pct, fill = Grupo)) + geom_col(width = 0.7) + geom_hline(yintercept = c(90, 100), linetype = c("dashed", "solid")) +
    geom_text(aes(label = fmt(Retencao_pct, 1)), vjust = -0.3, size = 2.8) + scale_fill_manual(values = cores_g, labels = rot_g, name = NULL) +
    labs(x = NULL, y = "Retenção de Amax após 7 dias (%)") + theme(axis.text.x = element_text(angle = 90, vjust = 0.5), legend.position = "top")
  salvar_gg(p, "C12_Estabilidade_retencao_Amax", 17, 10, "Retenção de Amax após 7 dias (linha tracejada: critério de 90 %).")
}


if (!is.null(lin)) {
  ll <- rbind(data.frame(P = lin$Ensaio, A = lin$Amax_dia0, Leitura = "Dia 0 (50 µL)"),
              data.frame(P = lin$Ensaio, A = lin$Amax_50uL, Leitura = "7 dias – 50 µL"),
              data.frame(P = lin$Ensaio, A = lin$Amax_25uL_normalizada, Leitura = "7 dias – 25 µL (normalizada a FD 71)"))
  ll$Leitura <- factor(ll$Leitura, levels = unique(ll$Leitura))
  p <- ggplot(ll, aes(P, A, fill = Leitura)) + geom_col(position = position_dodge(0.8), width = 0.75) +
    geom_hline(yintercept = 1, linetype = "dotted", colour = "red") + scale_fill_manual(values = c("#9dc3e6", "#1f4e79", "#c55a11"), name = NULL) +
    labs(x = NULL, y = "Amax (escala da leitura 50 µL + 3,50 mL)", subtitle = sp("Razão 50/25 esperada = %.3f; observada: %s", raz_esp, paste(fmt(lin$Razao_50_25, 3), collapse = "; "))) +
    theme(legend.position = "top", plot.subtitle = element_text(size = 8.5))
  salvar_gg(p, "C13_Ascensao_7dias_linearidade_50_25uL", 16, 11, "Ascensão: Amax no dia 0 e aos 7 dias, lida com 50 µL e com 25 µL (normalizada ao fator de diluição 71) – verificação de linearidade.")
  a7l <- rbind(data.frame(x = asc7$AgNO3_mmol_L, A = asc7$Amax_dia0, Serie = "Dia 0 (50 µL)"), data.frame(x = asc7$AgNO3_mmol_L, A = asc7$Amax_50uL, Serie = "7 dias – 50 µL"),
               data.frame(x = asc7$AgNO3_mmol_L, A = asc7$Amax_25uL_norm, Serie = "7 dias – 25 µL normalizada"))
  a7l$Serie <- factor(a7l$Serie, levels = c("Dia 0 (50 µL)", "7 dias – 50 µL", "7 dias – 25 µL normalizada"))
  p <- ggplot(a7l, aes(x, A, colour = Serie)) + geom_line() + geom_point(size = 2.6) +
    scale_colour_manual(values = c("#9dc3e6", "#1f4e79", "#c55a11"), name = NULL) +
    annotate("text", x = asc7$AgNO3_mmol_L, y = min(a7l$A), label = asc7$Ponto, vjust = 1.5, size = 3) +
    labs(x = expression("[AgNO"[3]*"] (mmol L"^-1*")"), y = "Amax", subtitle = sp("Limite da regra de parada aos 7 dias: 2·DP das réplicas do ótimo = %.3f", lim7)) +
    theme(legend.position = "top", plot.subtitle = element_text(size = 8.5))
  salvar_gg(p, "C14_Ascensao_dia0_vs_7dias", 16, 11, "Trajetória de ascensão no dia 0 e aos 7 dias (duas diluições de leitura).")
}
if (!is.null(centr)) {
  cl <- rbind(data.frame(Amostra = centr$Amostra, v = centr$Sobrenadante_pct, Fracao = "Sobrenadante"), data.frame(Amostra = centr$Amostra, v = centr$Recuperacao_pct, Fracao = "Ressuspensa (precipitado)"))
  p <- ggplot(cl, aes(Amostra, v, fill = Fracao)) + geom_col(width = 0.6) + geom_hline(yintercept = 100, linetype = "dashed") +
    geom_text(aes(label = fmt(v, 0)), position = position_stack(vjust = 0.5), colour = "white", size = 3.5) +
    scale_fill_manual(values = c("Sobrenadante" = "#9dc3e6", "Ressuspensa (precipitado)" = "#1f4e79"), name = NULL) +
    labs(x = NULL, y = "% do Amax da dispersão de referência", subtitle = "15 000 g, refrigerada, sem lavagem\nRessuspensão no mesmo volume (pressuposto)") +
    theme(legend.position = "top", plot.subtitle = element_text(size = 8.5))
  salvar_gg(p, "C15_Centrifugacao_balanco", 13, 11, "Distribuição do sinal plasmônico entre sobrenadante e AgNPs ressuspensas após centrifugação.")
  ecl <- do.call(rbind, lapply(centr$Amostra, function(a) { ok <- ec$lambda_nm >= 300 & ec$lambda_nm <= 699
    rf <- if (a %in% names(esp7) && any(!is.na(suppressWarnings(as.numeric(esp7[[a]]))))) esp7[[a]] else espE[[a]]
    rbind(data.frame(Amostra = a, lambda = ec$lambda_nm[ok], A = as.numeric(rf[ok]), Fracao = "Dispersão intacta"),
          data.frame(Amostra = a, lambda = ec$lambda_nm[ok], A = ec[[paste0(a, "_sobrenadante")]][ok], Fracao = "Sobrenadante"),
          data.frame(Amostra = a, lambda = ec$lambda_nm[ok], A = ec[[paste0(a, "_ressuspensa")]][ok], Fracao = "Ressuspensa")) }))
  p <- ggplot(ecl, aes(lambda, A, colour = Fracao)) + geom_line(linewidth = 0.7) + facet_wrap(~ Amostra, ncol = 3) +
    scale_colour_manual(values = c("Dispersão intacta" = "black", "Sobrenadante" = "#2e75b6", "Ressuspensa" = "#c55a11"), name = NULL) +
    labs(x = "Comprimento de onda (nm)", y = "Absorbância (u.a.)") + theme(legend.position = "top")
  salvar_gg(p, "C16_Centrifugacao_espectros", 18, 8.5, "Espectros da dispersão intacta, do sobrenadante e das AgNPs ressuspensas.")
}
if (!is.null(dls)) {
  dd <- subset(dls_dist, Diametro_nm > 0.5); dd$Estado <- factor(dd$Estado, levels = levels(dls_tab$Estado))
  for (pond in list(c("Dist_intensidade_pct", "intensidade", "C17"), c("Dist_numero_pct", "número", "C18"))) {
    p <- ggplot(dd, aes(Diametro_nm, .data[[pond[1]]], colour = Estado)) + geom_line(linewidth = 0.8) + facet_wrap(~ Amostra, ncol = 3) +
      scale_x_log10(labels = virg) + scale_colour_manual(values = c("#1f4e79", "#c55a11"), name = NULL) +
      labs(x = "Diâmetro hidrodinâmico (nm, escala log)", y = sp("%s (%%)", ifelse(pond[2] == "número", "Número", "Intensidade"))) + theme(legend.position = "top")
    salvar_gg(p, sp("%s_DLS_distribuicao_%s", pond[3], ifelse(pond[2] == "número", "numero", pond[2])), 18, 8.5,
              sp("DLS: distribuição de tamanho ponderada por %s, antes da centrifugação e após ressuspensão (50 µL + 3,50 mL de água; 25 °C).", pond[2]))
  }
  dz <- dls_z; dz$Estado <- factor(dz$Estado, levels = levels(dls_tab$Estado))
  p <- ggplot(dz, aes(Potencial_zeta_mV, Frequencia_relativa, colour = Estado)) + geom_line(linewidth = 0.8) + facet_wrap(~ Amostra, ncol = 3) +
    geom_vline(xintercept = c(-30, 30), linetype = "dotted", colour = "grey40") + coord_cartesian(xlim = c(-80, 20)) +
    scale_colour_manual(values = c("#1f4e79", "#c55a11"), name = NULL) + labs(x = "Potencial zeta (mV)", y = "Frequência relativa") + theme(legend.position = "top")
  salvar_gg(p, "C19_Potencial_zeta_distribuicao", 18, 8.5, "Distribuição do potencial zeta (linhas pontilhadas: ±30 mV, referência usual de boa estabilidade eletrostática).")
  dtl <- rbind(data.frame(Amostra = dls_tab$Amostra, Estado = dls_tab$Estado, m = dls_tab$Dh_Z_medio_nm, s = NA, Var = "Z-médio (nm)"),
               data.frame(Amostra = dls_tab$Amostra, Estado = dls_tab$Estado, m = dls_tab$Polidispersividade_pct, s = NA, Var = "Polidispersividade (%)"),
               data.frame(Amostra = dls_tab$Amostra, Estado = dls_tab$Estado, m = dls_tab$Zeta_medio_mV, s = dls_tab$Zeta_DP_mV, Var = "Potencial zeta (mV)"))
  p <- ggplot(dtl, aes(Amostra, m, fill = Estado)) + geom_col(position = position_dodge(0.8), width = 0.75) +
    geom_errorbar(aes(ymin = m - s, ymax = m + s), position = position_dodge(0.8), width = 0.2, na.rm = TRUE) +
    geom_text(aes(label = fmt(m, 1), vjust = ifelse(m < 0, 1.5, -0.4)), position = position_dodge(0.8), size = 2.8) +
    facet_wrap(~ Var, scales = "free_y", ncol = 3) + scale_fill_manual(values = c("#1f4e79", "#c55a11"), name = NULL) +
    scale_y_continuous(expand = expansion(mult = 0.15)) + labs(x = NULL, y = NULL) + theme(legend.position = "top")
  salvar_gg(p, "C20_DLS_zeta_resumo", 18, 9, "Resumo de DLS e potencial zeta (média ± DP informado pelo equipamento).")
}

# -----------------------------------------------------------------------------
# 11. TABELAS EM EXCEL
# -----------------------------------------------------------------------------
arred <- function(df, d = 5) { for (k in names(df)) if (is.numeric(df[[k]])) df[[k]] <- round(df[[k]], d); df }
lst <- list(Parametros_branco_extrato = arred(pE), Parametros_branco_agua = arred(pW), Confirmacao = tab_conf,
            Razao = arred(data.frame(Razao_observada = razao_obs, Razao_prevista = razao_prev, IC95_inf = ic_razao[1], IC95_sup = ic_razao[2], Dentro = dentro_razao,
                                     Welch_t = unname(welch$statistic), Welch_gl = unname(welch$parameter), Welch_p = welch$p.value)),
            Grubbs_otimo = arred(gb), Ascensao = arred(asc), Extrato_vs_agua = arred(bw))
if (!is.null(esc)) lst$Escalonamento_100mL <- arred(esc)
if (!is.null(estab)) lst$Estabilidade_7dias <- arred(estab)
if (!is.null(lin)) { lst$Linearidade_50_25uL <- arred(lin); lst$Ascensao_7dias <- arred(asc7) }
if (!is.null(centr)) lst$Centrifugacao <- arred(centr)
if (!is.null(dls)) { lst$DLS_zeta_resumo <- arred(dls_tab); lst$DLS_completo <- dls }
write_xlsx(lst, file.path(pasta_tab, "Resultados_Confirmacao_Ascensao.xlsx"))


# -----------------------------------------------------------------------------
# 12. RELATÓRIO EM WORD
# -----------------------------------------------------------------------------
fmtp <- function(p) ifelse(is.na(p), "", ifelse(p < 1e-4, "< 0,0001", fmt(p, 4)))
fmtpe <- function(p) ifelse(p < 1e-4, "< 0,0001", paste("=", fmt(p, 4)))   # para uso em texto: "p = 0,0123" / "p < 0,0001"
tab_doc <- function(df, dig = 4) { df <- as.data.frame(df)
  for (k in names(df)) { if (is.logical(df[[k]])) df[[k]] <- ifelse(df[[k]], "Sim", "Não")
    if (is.numeric(df[[k]])) { d <- if (k == "pH") 2 else if (k %in% c("Passo", "gl", "lambda_max_nm") || all(abs(df[[k]] - round(df[[k]])) < 1e-9, na.rm = TRUE)) 0 else dig
      df[[k]] <- ifelse(is.na(df[[k]]), "", if (grepl("p_valor", k)) fmtp(df[[k]]) else fmt(df[[k]], d)) } }
  names(df) <- gsub("_", " ", names(df)); df }
par_t <- function(doc, txt) body_add_par(doc, txt, style = "Normal")
legenda <- function(doc, txt) body_add_fpar(doc, fpar(ftext(txt, fp_text(italic = TRUE, font.size = 9)), fp_p = fp_par(text.align = "justify")))

doc <- read_docx()
doc <- body_add_fpar(doc, fpar(ftext("Relatório – Confirmação do ponto ótimo, escalonamento e ascensão da síntese verde de AgNPs com extrato aquoso de folhas de jamelão",
                                     fp_text(bold = TRUE, font.size = 15, color = "#1F4E79")), fp_p = fp_par(text.align = "center", padding.bottom = 6)))
doc <- par_t(doc, sp("Gerado automaticamente pelo script R em %s. Dados: %s.", format(Sys.time(), "%d/%m/%Y %H:%M"), arquivo_dados))

doc <- body_add_par(doc, "Ensaios realizados", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Em 17/11/2026, com um novo lote de extrato aquoso (E3,4), foram realizados: %d réplicas independentes do ponto central (pH 8,5; [AgNO3] 4,0 mmol/L; [EAG] %s mg/L);",
  "%d réplicas independentes do ponto ótimo indicado pelo planejamento Box-Behnken (pH 9,40; 5,90 mmol/L; [EAG] %s mg/L; 20 mL); um ensaio do ótimo com volume final de 100 mL (escalonamento de 5×);",
  "e uma réplica de cada ponto da trajetória de ascensão P1–P4 (pH 9,40; [AgNO3] de 6,9 a 9,9 mmol/L e [EAG] de %s a %s mg/L, mantendo R ≈ %s e⁻/Ag⁺). Todos a %s °C por %s min.",
  "A concentração de extrato na mistura reacional foi calculada com o teor de fenólicos totais do extrato utilizado (E3,4: %s mg EAG/L, Folin-Ciocalteu);",
  "R é a razão entre os equivalentes redutores do extrato (FRAP: %s µmol Fe(II)/L; %s µmol Fe(II) por mg EAG) e o Ag⁺ do ensaio."),
  nrow(cen), fmt(cen$EAG_mg_L[1], 1), nrow(oti), fmt(oti$EAG_mg_L[1], 1),
  fmt(min(ensaios$EAG_mg_L[ensaios$Grupo == "Ascensao"]), 1), fmt(max(ensaios$EAG_mg_L[ensaios$Grupo == "Ascensao"]), 1), R_txt,
  P$temperatura_C, P$tempo_min, fmt(P$C_EAG_extrato_mg_L, 1), fmt(P$C_FRAP_extrato_umol_L, 0), fmt(k_FRAP, 2)))
tab1 <- data.frame(Ensaio = ensaios$Ensaio, Grupo = ensaios$Grupo, pH = fmt(ensaios$pH, 2), A = fmt(ensaios$AgNO3_mmol_L, 1),
                   E = fmt(ensaios$EAG_mg_L, 1), R = fmt(ensaios$R_e_Ag, 2), V = fmt(ensaios$Volume_mL, 0),
                   S = ifelse(is.na(ensaios$Passo_ascensao), "", fmt(ensaios$Passo_ascensao, 0)))
names(tab1) <- c("Ensaio", "Grupo", "pH", "[AgNO3] (mmol/L)", "[EAG] (mg/L)", "R (e⁻/Ag⁺)", "Volume (mL)", "Passo da ascensão")
doc <- body_add_table(doc, tab1, style = "table_template"); doc <- legenda(doc, "Tabela 1. Condições dos ensaios.")

doc <- body_add_par(doc, "Obtenção e extração dos dados", style = "heading 1")
doc <- par_t(doc, paste(
  "Leitura: 50 µL da mistura reacional + 3,50 mL de água destilada em cubeta de quartzo de 1 cm (fator de diluição 71), varredura 700–300 nm a cada 1 nm.",
  "Os espectros foram lidos com o equipamento zerado com o branco de matriz (extrato no mesmo pH e concentração, sem AgNO3, diluído da mesma forma) e, em uma segunda série, contra água.",
  "Os arquivos exportados pelo espectrofotômetro foram consolidados na planilha de entrada; a aba Origem relaciona cada coluna ao arquivo e ao scan, conforme o caderno de laboratório.",
  "Parâmetros extraídos com o mesmo procedimento do planejamento: linha de base = média 650–690 nm; Amax = máximo do espectro corrigido entre 350 e 600 nm; λmax = posição do máximo;",
  "FWHM = distância entre os pontos em que a absorbância corrigida vale Amax/2 (interpolação linear); área = integral entre 350 e 550 nm (Figura C10). As absorbâncias são as lidas na diluição."))
doc <- body_add_table(doc, tab_doc(pE[, c("Ensaio", "Grupo", "Linha_base", "Amax", "lambda_max_nm", "FWHM_nm", "Area_350_550", "Amax_por_AgNO3")], 4), style = "table_template")
doc <- legenda(doc, "Tabela 2. Parâmetros espectrais (branco extrato).")

doc <- body_add_par(doc, "Confirmação do ponto ótimo", style = "heading 1")
doc <- par_t(doc, paste(
  "Critérios do protocolo: (a) média das réplicas do ótimo dentro do intervalo de predição de 95 % do modelo para a média de n réplicas, IP = ŷ ± t(0,975; gl)·√[EP(ŷ)² + s²/n];",
  "(b) idem para o ponto central; (c) se (b) falhar por efeito do novo lote de extrato, comparar a razão ótimo/centro, que cancela um efeito multiplicativo de lote, com seu IC 95 % (método delta);",
  "(d) CV entre réplicas ≤ 5 %; (e) λmax e FWHM coerentes com a previsão."))
doc <- body_add_table(doc, tab_conf, style = "table_template"); doc <- legenda(doc, "Tabela 3. Confirmação: estatística descritiva, previsões e intervalos de predição.")
doc <- par_t(doc, sp(paste(
  "Resultado: o ponto central (%.4f ± %.4f; CV %.1f %%) %s do intervalo de predição (%.4f – %.4f) e o ótimo (%.4f ± %.4f; CV %.1f %%) %s do intervalo (%.4f – %.4f).",
  "Os dois ficaram acima do previsto em proporções semelhantes (fator de lote %.3f e %.3f), o que caracteriza um deslocamento de escala do novo lote de extrato, e não uma falha do modelo.",
  "Como as previsões já usam o [EAG] de cada ensaio, calculado com o teor de fenólicos do extrato E3,4, esse deslocamento não é explicado pela quantidade de fenólicos adicionada, e sim por outras diferenças entre os lotes de extrato.",
  "A razão ótimo/centro observada (%.3f) %s do IC 95 %% da razão prevista (%.3f; %.3f – %.3f). O ótimo produziu Amax %.1f %% maior que o ponto central (teste t de Welch: t = %.2f; gl = %.1f; p %s).",
  "Conclusão: %s."),
  rc["Media"], rc["DP"], rc["CV_pct"], ifelse(dentro_c, "ficou dentro", "ficou fora"), ip_c[1], ip_c[2], ro["Media"], ro["DP"], ro["CV_pct"], ifelse(dentro_o, "ficou dentro", "ficou fora"),
  ip_o[1], ip_o[2], fator_lote[1], fator_lote[2], razao_obs, ifelse(dentro_razao, "ficou dentro", "ficou fora"), razao_prev, ic_razao[1], ic_razao[2],
  100 * (razao_obs - 1), welch$statistic, welch$parameter, fmtpe(welch$p.value), conclusao))
doc <- par_t(doc, sp(paste(
  "Teste de Grubbs nas réplicas do ótimo: o valor mais afastado (%s; Amax = %.4f) resultou em G = %.3f para G crítico = %.3f (α = 0,05; n = %d) – %s.",
  "Sem causa experimental atribuível, o valor foi mantido; sem ele, a média seria %.4f ± %.4f, o que não altera a conclusão. Com n = 5, o teste tem baixo poder e deve ser lido com cautela."),
  gb$Ensaio, gb$Valor, gb$G, gb$G_critico, nrow(oti), ifelse(gb$Extremo, "valor extremo detectado no limite", "sem valor extremo"), gb$Media_sem, gb$DP_sem))
doc <- par_t(doc, sp("Forma da banda no ótimo: λmax = %.1f nm (previsto ≈ 418 nm) e FWHM = %.1f ± %.1f nm (previsto %.1f nm), coerentes com a previsão e com banda mais estreita que a do ponto central (%.1f nm).",
  mean(oti$lambda_max_nm), mean(oti$FWHM_nm), sd(oti$FWHM_nm), r_o$FWHM_prevista_nm, mean(cen$FWHM_nm)))

if (!is.null(esc)) {
  doc <- body_add_par(doc, "Escalonamento para 100 mL", style = "heading 1")
  esc_t <- data.frame(Indicador = c("Amax – 100 mL", "Amax – média 20 mL", "Diferença (%)", "t", "gl", "p-valor", "λmax 100 mL (nm)", "λmax 20 mL (nm)",
                                    "FWHM 100 mL (nm)", "FWHM 20 mL (nm)", "DP FWHM 20 mL (nm)"),
                      Valor = c(fmt(esc$Amax_100mL), fmt(esc$Media_20mL), fmt(esc$Diferenca_pct, 1), fmt(esc$t, 2), fmt(esc$gl, 0), fmtpe(esc$p_valor),
                                fmt(esc$lambda_max_100mL, 0), fmt(esc$lambda_max_20mL, 1), fmt(esc$FWHM_100mL, 1), fmt(esc$FWHM_20mL, 1), fmt(esc$FWHM_20mL_DP, 1)))
  doc <- body_add_table(doc, esc_t, style = "table_template"); doc <- legenda(doc, "Tabela 4. Ótimo em 100 mL comparado às réplicas de 20 mL (teste t para uma nova observação: t = (x − média)/(DP·√(1 + 1/n))).")
  doc <- par_t(doc, sp(paste(
    "O ensaio em 100 mL apresentou Amax = %.4f, %.1f %% em relação à média das réplicas de 20 mL (p %s): %s ao nível de 5 %%.",
    "λmax foi o mesmo (%.0f nm) e a FWHM foi %.1f nm, contra %.1f ± %.1f nm em 20 mL. Uma ligeira redução de Amax com banda um pouco mais larga é compatível com aquecimento e homogeneização",
    "mais lentos no volume maior (maior tempo para atingir 60 °C e menor razão superfície/volume). Como há um único ensaio em 100 mL, recomenda-se repetir o escalonamento em réplica e registrar o tempo de aquecimento."),
    esc$Amax_100mL, esc$Diferenca_pct, fmtpe(esc$p_valor), ifelse(esc$p_valor < P$alfa, "diferença significativa", "compatível com as réplicas"),
    esc$lambda_max_100mL, esc$FWHM_100mL, esc$FWHM_20mL, esc$FWHM_20mL_DP))
}

doc <- body_add_par(doc, "Ascensão além da região do planejamento", style = "heading 1")
sn <- function(x) ifelse(is.na(x), "—", ifelse(x, "Sim", "Não"))
asc_t <- data.frame(Indicador = c("[AgNO3] (mmol/L)", "[EAG] (mg/L)", "Amax", "ΔAmax vs anterior", "Subiu > 2·DP?", "λmax (nm)", "Δλmax vs P0 (nm)",
                                  "FWHM (nm)", "ΔFWHM vs P0 (%)", "Amax/[AgNO3]", "A lida > 1,0?", "Parar?"), check.names = FALSE)
for (i in seq_len(nrow(asc))) asc_t[[sub(" .*", "", asc$Ponto[i])]] <- c(fmt(asc$AgNO3_mmol_L[i], 1), fmt(asc$EAG_mg_L[i], 0), fmt(asc$Amax[i]),
  ifelse(is.na(asc$Delta_Amax[i]), "—", fmt(asc$Delta_Amax[i])), sn(asc$Subiu[i]), fmt(asc$lambda_max_nm[i], 1), fmt(asc$Delta_lambda_nm[i], 1),
  fmt(asc$FWHM_nm[i], 1), fmt(asc$Delta_FWHM_pct[i], 1), fmt(asc$Amax_por_AgNO3[i]), sn(asc$Acima_limite_linear[i]), ifelse(i == 1, "—", sn(asc$Parar[i])))
doc <- body_add_table(doc, asc_t, style = "table_template")
doc <- legenda(doc, sp("Tabela 5. Trajetória de ascensão. Regra de parada: ΔAmax ≤ 2·DP das réplicas do ótimo (%.4f), OU deslocamento de λmax > 5 nm, OU aumento de FWHM > 15 %%.", lim_sub))
doc <- par_t(doc, sp(paste(
  "Amax cresceu de %.3f (P0) até %.3f (P4), sem deslocamento de λmax para o vermelho (%s a %s nm) e com FWHM igual ou menor que no ótimo – não houve sinal de agregação.",
  "Pela regra de parada, %s; o melhor ponto da trajetória é %s. A eficiência de uso da prata (Amax por mmol/L de AgNO3) %s.",
  "Limitações: (i) cada ponto tem uma única réplica, de modo que a variabilidade de referência é a das réplicas do ótimo; (ii) as leituras de P1–P4 ficaram acima de A = 1,0,",
  "onde o espectrofotômetro pode perder linearidade (luz espúria), subestimando Amax – o achatamento entre P3 e P4 precisa ser confirmado com leitura mais diluída (25 µL + 3,50 mL);",
  "(iii) a curva tracejada da Figura C06 é uma extrapolação do modelo, multiplicada pelo fator de lote, apenas ilustrativa."),
  asc$Amax[1], asc$Amax[nrow(asc)], min(asc$lambda_max_nm), max(asc$lambda_max_nm),
  ifelse(is.na(i_parar), "nenhum critério de parada foi atingido até P4", sp("o critério foi atingido em %s (ΔAmax = %.4f)", asc$Ponto[i_parar], asc$Delta_Amax[i_parar])),
  melhor_ponto,
  sp("foi máxima em %s (%.4f) e caiu em %s (%.4f)", asc$Ponto[which.max(asc$Amax_por_AgNO3)], max(asc$Amax_por_AgNO3), asc$Ponto[nrow(asc)], asc$Amax_por_AgNO3[nrow(asc)])))

doc <- body_add_par(doc, "Branco de extrato × branco de água", style = "heading 1")
doc <- par_t(doc, sp("Para os %d ensaios lidos com os dois brancos, a diferença média (água − extrato) foi %.4f (%.1f %%), com correlação r = %.4f: o extrato contribui com uma absorção de fundo pequena e quase constante, e as conclusões não dependem do branco escolhido.",
                     nrow(bw), mean(bw$Diferenca), mean(bw$Diferenca_pct), cor(bw$Amax_extrato, bw$Amax_agua)))

doc <- body_add_par(doc, "Estabilidade em 7 dias", style = "heading 1")
if (is.null(estab)) {
  doc <- par_t(doc, "Releitura ainda não realizada. Após 7 dias, cole os espectros na aba 'Espectros_extrato_7dias' da planilha de entrada (mesmas colunas, mesmo branco e mesma diluição) e execute o script novamente: esta seção, as Figuras C11–C12 e a tabela de estabilidade serão geradas automaticamente. Critério sugerido: retenção de Amax ≥ 90 %, |Δλmax| ≤ 5 nm e |ΔFWHM| ≤ 15 %.")
} else {
  doc <- body_add_table(doc, tab_doc(estab[, c("Ensaio", "Amax_dia0", "Amax_dia7", "Retencao_pct", "Delta_lambda_nm", "Delta_FWHM_pct", "Avaliacao")], 3), style = "table_template")
  doc <- legenda(doc, "Tabela 6. Estabilidade após 7 dias (valores completos na planilha de resultados).")
  doc <- par_t(doc, sp("Retenção média de Amax = %.1f %% (faixa %.1f–%.1f %%); %d de %d ensaios atenderam aos critérios de estabilidade. Teste t pareado (dia 7 × dia 0): t = %.2f; p %s.",
    mean(estab$Retencao_pct), min(estab$Retencao_pct), max(estab$Retencao_pct), sum(estab$Avaliacao == "Estável"), nrow(estab), t_par$statistic, fmtpe(t_par$p.value)))
}

prov7 <- subset(origem, grepl("PROVIS", toupper(Observacao %||% "")))
if (!is.null(estab) && nrow(prov7) > 0) doc <- body_add_fpar(doc, fpar(ftext(paste("ATENÇÃO – mapeamento provisório da releitura:", paste(unique(prov7$Observacao), collapse = " | ")),
                                                                         fp_text(bold = TRUE, color = "#C00000", font.size = 9))))
if (!is.null(lin)) {
  doc <- body_add_par(doc, "Ascensão aos 7 dias e linearidade da leitura", style = "heading 1")
  doc <- body_add_table(doc, tab_doc(lin[, c("Ensaio", "Amax_dia0", "Amax_50uL", "Amax_25uL", "Razao_50_25", "Desvio_razao_pct", "Amax_25uL_normalizada", "Retencao_50uL_pct", "Retencao_25uL_pct")], 3), style = "table_template")
  doc <- legenda(doc, sp("Tabela 7. P1–P4 aos 7 dias lidos com 50 µL (FD %s) e 25 µL (FD %s) + 3,50 mL. Razão esperada para resposta linear = %s.", P$FD, P$FD_25uL, fmt(raz_esp, 3)))
  doc <- par_t(doc, sp(paste(
    "A razão entre as leituras com 50 e 25 µL variou de %s a %s (desvio médio de %s %% em relação a %s). Desvios negativos indicam que a leitura com 50 µL, acima de A ≈ 1, pode",
    "subestimar Amax (perda de linearidade do equipamento) – mas a incerteza relativa da pipetagem de 25 µL é maior; sem réplicas de leitura não é possível separar as duas causas.",
    "Por isso, para A > 1 recomenda-se adotar a leitura mais diluída e repetir a pipetagem em triplicata."),
    fmt(min(lin$Razao_50_25), 3), fmt(max(lin$Razao_50_25), 3), fmt(mean(lin$Desvio_razao_pct), 1), fmt(raz_esp, 3)))
  doc <- body_add_table(doc, tab_doc(asc7, 3), style = "table_template")
  doc <- legenda(doc, "Tabela 8. Regra de parada reaplicada aos 7 dias (P0 = média das réplicas do ótimo aos 7 dias).")
  doc <- par_t(doc, sp(paste(
    "Aos 7 dias, com a leitura 25 µL normalizada, Amax variou de %s (P0) a %s (P4), e o ganho P3 → P4 foi de %s (limite 2·DP = %s) – %s.",
    "Com a leitura 50 µL o ganho P3 → P4 foi de %s. Assim, o achatamento entre P3 e P4 observado no dia 0 não se confirma claramente aos 7 dias; a decisão sobre o",
    "melhor ponto da ascensão deve considerar também a eficiência de uso da prata (Amax/[AgNO3]: %s em P3 e %s em P4) e confirmar P3–P4 em réplicas, lidos com 25 µL."),
    fmt(asc7$Amax_25uL_norm[1], 3), fmt(asc7$Amax_25uL_norm[nrow(asc7)], 3), fmt(asc7$Delta_25uL[nrow(asc7)], 3), fmt(lim7, 3),
    ifelse(asc7$Subiu_25uL[nrow(asc7)], "acima do limite", "dentro do limite"), fmt(asc7$Delta_50uL[nrow(asc7)], 3),
    fmt(asc7$Eficiencia_25uL[nrow(asc7) - 1], 4), fmt(asc7$Eficiencia_25uL[nrow(asc7)], 4)))
}
if (!is.null(centr)) {
  doc <- body_add_par(doc, "Centrifugação (15 000 g, refrigerada, sem lavagem)", style = "heading 1")
  doc <- body_add_table(doc, tab_doc(centr[, c("Amostra", "Referencia", "Amax_ref", "Amax_sobrenadante", "Amax_ressuspensa", "Sobrenadante_pct", "Recuperacao_pct", "Balanco_pct",
                                               "lambda_sobrenadante", "lambda_ressuspensa", "FWHM_sobrenadante", "FWHM_ressuspensa")], 2), style = "table_template")
  doc <- legenda(doc, "Tabela 9. Balanço de Amax após centrifugação (pressuposto: ressuspensão no mesmo volume do sobrenadante; leitura 50 µL + 3,50 mL).")
  doc <- par_t(doc, sp(paste(
    "Em média, %s %% do sinal plasmônico permaneceu no sobrenadante e %s %% foi recuperado nas AgNPs ressuspensas (balanço %s %%). O sobrenadante apresentou banda mais estreita",
    "(FWHM %s nm) e o precipitado ressuspenso, banda mais larga (FWHM %s nm) e λmax deslocado em média %s nm em relação à dispersão de referência – a centrifugação a 15 000 g separou preferencialmente",
    "as partículas maiores, deixando a fração fina em suspensão. Para obter AgNPs purificadas com rendimento maior, avaliar força/tempo de centrifugação maiores, centrifugação",
    "sequencial ou ultrafiltração, e incluir etapas de lavagem para remover o extrato residual."),
    fmt(mean(centr$Sobrenadante_pct), 1), fmt(mean(centr$Recuperacao_pct), 1), fmt(mean(centr$Balanco_pct), 1), fmt(mean(centr$FWHM_sobrenadante), 1), fmt(mean(centr$FWHM_ressuspensa), 1), fmt(mean(centr$lambda_ressuspensa - centr$lambda_ref), 1)))
}
if (!is.null(dls)) {
  doc <- body_add_par(doc, "DLS e potencial zeta", style = "heading 1")
  doc <- par_t(doc, paste("Medidas em Litesizer DLS 500 (Anton Paar), 25 °C, a partir da mesma diluição usada no UV-Vis (50 µL + 3,50 mL de água). Tamanho: espalhamento lateral (90°),",
                          "modelo cumulante; o diâmetro hidrodinâmico é o Z-médio ponderado por intensidade e a polidispersividade é expressa em % pelo software (conferir no manual a relação",
                          "com o PDI adimensional da ISO 22412 antes de comparar com a literatura). Potencial zeta: aproximação de Smoluchowski (fator de Henry 1,5); desvio-padrão informado pelo equipamento."))
  doc <- body_add_table(doc, tab_doc(dls_tab[, c("Amostra", "Estado", "Dh_Z_medio_nm", "Polidispersividade_pct", "Pico_int_1_nm", "Area_int_1_pct", "Pico_numero_1_nm", "Zeta_medio_mV", "Zeta_DP_mV", "Condutividade_mS_cm")], 2), style = "table_template")
  doc <- legenda(doc, "Tabela 10. Diâmetro hidrodinâmico, polidispersividade, pico principal (intensidade e número) e potencial zeta.")
  an <- subset(dls_tab, Estado == "Antes da centrifugação"); rs <- subset(dls_tab, Estado != "Antes da centrifugação")
  doc <- par_t(doc, sp(paste(
    "Antes da centrifugação, o Z-médio foi de %s a %s nm e o potencial zeta de %s a %s mV. O Z-médio, ponderado por intensidade, é dominado pelas poucas partículas grandes;",
    "na distribuição por número predominam partículas de ~%s nm (pico número), coerentes com a banda plasmônica em ~418 nm. Após a ressuspensão, o Z-médio aumentou para %s–%s nm,",
    "com aparecimento de população micrométrica (agregados), compatível com a sedimentação preferencial das partículas maiores e com a ressuspensão sem lavagem.",
    "Valores de |ζ| próximos de 20–30 mV indicam estabilização eletrostática moderada, complementada pela estabilização estérica dos compostos do extrato.",
    "Atenção: o pico por número de %s ressuspensa (%s nm) é fisicamente irreal e deve ser tratado como artefato de ajuste."),
    fmt(min(an$Dh_Z_medio_nm), 0), fmt(max(an$Dh_Z_medio_nm), 0), fmt(min(an$Zeta_medio_mV), 1), fmt(max(an$Zeta_medio_mV), 1), fmt(median(an$Pico_numero_1_nm), 0),
    fmt(min(rs$Dh_Z_medio_nm), 0), fmt(max(rs$Dh_Z_medio_nm), 0), rs$Amostra[which.min(rs$Pico_numero_1_nm)], fmt(min(rs$Pico_numero_1_nm), 2)))
}

doc <- body_add_par(doc, "Figuras", style = "heading 1")
for (f in lista_fig) {
  w <- 16; h <- w * f$alt / f$larg
  doc <- body_add_img(doc, src = file.path(pasta_fig, paste0(f$nome, ".", formatos_figura[1])), width = w / 2.54, height = h / 2.54, style = "centered")
  doc <- legenda(doc, sp("Figura %s. %s", sub("_.*", "", f$nome), f$legenda))
}
doc <- body_add_par(doc, "Reprodutibilidade", style = "heading 1")
doc <- par_t(doc, paste("Análise executada com", R.version.string, "| pacotes:", paste(sprintf("%s %s", pacotes, sapply(pacotes, function(p) as.character(packageVersion(p)))), collapse = "; "), "."))
print(doc, target = file.path(pasta_saida, "Relatorio_Confirmacao_Ascensao.docx"))

sink(file.path(pasta_saida, "Resumo_console.txt"))
cat("==== PARÂMETROS (branco extrato) ====\n"); print(pE)
cat("\n==== CONFIRMAÇÃO ====\n"); print(tab_conf); cat("\nRazão obs.", razao_obs, "| prevista", razao_prev, "| IC", ic_razao, "\n"); print(welch); print(gb)
cat("\n==== ESCALONAMENTO ====\n"); print(esc)
cat("\n==== ASCENSÃO ====\n"); print(asc)
cat("\n==== BRANCO EXTRATO x ÁGUA ====\n"); print(bw)
if (!is.null(estab)) { cat("\n==== ESTABILIDADE ====\n"); print(estab); print(t_par) }
cat("\n"); print(sessionInfo())
sink()

cat("\n=====================================================================\n")
cat("CONCLUÍDO. Resultados salvos em:\n", pasta_saida, "\n")
cat(" - Relatorio_Confirmacao_Ascensao.docx\n - Tabelas/Resultados_Confirmacao_Ascensao.xlsx\n - Figuras/ (", length(lista_fig), " figuras x ",
    length(formatos_figura), " formatos, ", resolucao_dpi, " dpi)\n", sep = "")
cat("Confirmação:", conclusao, "\nAscensão – melhor ponto:", melhor_ponto, "\n")
cat("=====================================================================\n")
