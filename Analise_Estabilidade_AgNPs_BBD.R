###############################################################################
#  ESTABILIDADE DAS NANOPARTÍCULAS DE PRATA (AgNPs) DO PLANEJAMENTO BOX-BEHNKEN
#  Síntese verde com extrato aquoso de folhas de jamelão (síntese em 09/11/2026)
#
#  Programa de Pós-Graduação em Química – UFES
#  Responsável: Jane Schneider de Medeiros
#  Aplicação: Trabalho de Conclusão de Curso de Ana Júlia Barcellos Dias
#  Versão do script: 1.0 (18/11/2026)
#
#  O QUE ESTE SCRIPT FAZ
#   1. Lê "Dados_Estabilidade_BBD_para_R.xlsx": espectros UV-Vis de cada data de
#      leitura (uma aba por data), o mapa scan → corrida e as condições das corridas.
#   2. Extrai Amax, lambda_max, FWHM e área de cada espectro (mesmo procedimento
#      do planejamento Box-Behnken).
#   3. Calcula, para cada corrida e data: retenção de Amax, deslocamento de
#      lambda_max e variação de FWHM em relação ao dia da síntese, e classifica a
#      dispersão como "Estável" ou "Alteração" pelos critérios da aba Parametros.
#   4. Estatística por data (teste t pareado e Wilcoxon contra o dia 0),
#      repetibilidade dos pontos centrais, tendência temporal por corrida (com
#      estimativa do tempo para atingir 90 % de retenção) e relação da estabilidade
#      com as condições de síntese (pH, AgNO3, extrato, razão R).
#   5. Salva figuras (600 dpi), tabelas em Excel e relatório completo em Word.
#
#  ACOMPANHAMENTO MENSAL (6 meses)
#   A cada nova leitura: (1) crie na planilha a aba "Espectros_AAAA-MM-DD" com as
#   colunas exportadas pelo espectrofotômetro; (2) acrescente na aba "Leituras" uma
#   linha por scan (data, arquivo, nome da coluna, corrida); (3) rode o script.
#   Tudo (tabelas, figuras e relatório) é refeito com todas as datas.
#
#  COMO USAR (RStudio): cole o caminho da pasta no bloco 1 e clique em "Source".
#  Acentos trocados: File > Reopen with Encoding > UTF-8. Requer R >= 4.0.
###############################################################################


# =============================================================================
# 1. CONFIGURAÇÃO  >>>>>>>>>  EDITE APENAS ESTE BLOCO  <<<<<<<<<
# =============================================================================

# Caminho da PASTA onde está a planilha de dados (cole entre r"( e )"):
pasta_trabalho <- r"(C:\Users\janeq\OneDrive\DOUTORADO - AgNPs - TCC\CCD BOX BEHNKEN\ANALISE R - ESTABILIDADE BBD)"

arquivo_dados   <- "Dados_Estabilidade_BBD_para_R.xlsx"
formatos_figura <- c("jpg", "png")      # "jpg", "png", "tiff"
resolucao_dpi   <- 600

# =============================================================================
# FIM DA CONFIGURAÇÃO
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
  } else if (.Platform$OS.type == "windows" && interactive()) {
    pasta_trabalho <- utils::choose.dir(caption = "Selecione a pasta com a planilha de dados")
  }
}
caminho_dados <- file.path(pasta_trabalho, arquivo_dados)
if (!file.exists(caminho_dados)) stop("Planilha não encontrada em: ", caminho_dados, "\nConfira o caminho no bloco 1.")
pasta_saida <- file.path(pasta_trabalho, paste0("Resultados_Estabilidade_", format(Sys.Date(), "%Y-%m-%d")))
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
matriz  <- as.data.frame(read_excel(caminho_dados, sheet = "Matriz"))
mapa    <- as.data.frame(read_excel(caminho_dados, sheet = "Leituras", col_types = "text"))
par_tab <- as.data.frame(read_excel(caminho_dados, sheet = "Parametros", col_types = "text"))
P <- setNames(as.list(par_tab$Valor), par_tab$Parametro)
num <- function(x) as.numeric(gsub(",", ".", x))
for (k in c("busca_min_nm", "busca_max_nm", "base_min_nm", "base_max_nm", "area_min_nm", "area_max_nm", "FD",
            "retencao_min_pct", "delta_lambda_max_nm", "delta_FWHM_max_pct", "alfa")) P[[k]] <- num(P[[k]])
data0 <- as.Date(P$data_sintese)
mapa$Data_leitura <- as.Date(ifelse(grepl("^[0-9]{5}$", mapa$Data_leitura),
                                    as.character(as.Date(as.numeric(mapa$Data_leitura), origin = "1899-12-30")), mapa$Data_leitura))
mapa_ok <- subset(mapa, !is.na(Corrida) & Corrida != "")
datas <- sort(unique(mapa_ok$Data_leitura))
abas <- excel_sheets(caminho_dados)
espectros <- lapply(datas, function(d) { aba <- paste0("Espectros_", format(d, "%Y-%m-%d"))
  if (!aba %in% abas) stop("Falta a aba ", aba, " para a data ", d)
  e <- as.data.frame(read_excel(caminho_dados, sheet = aba)); e[order(e$lambda_nm), ] })
names(espectros) <- format(datas, "%Y-%m-%d")
provisorios <- subset(mapa, grepl("PROVIS", toupper(Status)))
cat("\nDatas de leitura:", paste(format(datas, "%d/%m/%Y"), collapse = ", "), "| scans mapeados:", nrow(mapa_ok),
    "| linhas PROVISÓRIAS no mapa:", nrow(provisorios), "\n")


# -----------------------------------------------------------------------------
# 4. EXTRAÇÃO DOS PARÂMETROS (mesmo procedimento do Box-Behnken)
# -----------------------------------------------------------------------------
#  linha de base = média 650–690 nm (700 nm excluído); Amax = máximo corrigido em
#  350–600 nm; lambda_max = posição; FWHM por interpolação linear em Amax/2;
#  área 350–550 nm (trapézios).
extrair <- function(lam, A) {
  A <- as.numeric(A); base <- mean(A[lam >= P$base_min_nm & lam <= P$base_max_nm]); Ac <- A - base
  jan <- which(lam >= P$busca_min_nm & lam <= P$busca_max_nm); im <- jan[which.max(Ac[jan])]
  am <- Ac[im]; meia <- am / 2
  l <- im; while (l > 1 && Ac[l] > meia) l <- l - 1
  r <- im; while (r < length(Ac) && Ac[r] > meia) r <- r + 1
  le <- if (Ac[l] <= meia) approx(Ac[c(l, l + 1)], lam[c(l, l + 1)], xout = meia)$y else NA
  ld <- if (Ac[r] <= meia) approx(Ac[c(r, r - 1)], lam[c(r, r - 1)], xout = meia)$y else NA
  ia <- which(lam >= P$area_min_nm & lam <= P$area_max_nm)
  data.frame(Linha_base = base, Amax = am, lambda_max_nm = lam[im], FWHM_nm = ld - le,
             Area_350_550 = sum(diff(lam[ia]) * (head(Ac[ia], -1) + tail(Ac[ia], -1)) / 2))
}
par_l <- do.call(rbind, lapply(seq_len(nrow(mapa_ok)), function(i) {
  m <- mapa_ok[i, ]; e <- espectros[[format(m$Data_leitura, "%Y-%m-%d")]]
  if (!m$Scan %in% names(e)) stop("Coluna ", m$Scan, " não existe na aba da data ", m$Data_leitura)
  cbind(Data = m$Data_leitura, Dias = as.numeric(m$Data_leitura - data0), Corrida = m$Corrida, Scan = m$Scan,
        Provisorio = grepl("PROVIS", toupper(m$Status)), extrair(e$lambda_nm, e[[m$Scan]]))
}))
par_l <- merge(par_l, matriz, by = "Corrida", sort = FALSE)
par_l$x1 <- (par_l$pH - 8.5) / 1.5; par_l$x2 <- (par_l$AgNO3_mmol_L - 4) / 2; par_l$x3 <- (par_l$EAG_mg_L - 400) / 200
par_l$R_e_Ag <- 2.06 * (par_l$EAG_mg_L / 400) * (4 / par_l$AgNO3_mmol_L)
ordem_c <- matriz$Corrida
par_l <- par_l[order(match(par_l$Corrida, ordem_c), par_l$Data), ]


# -----------------------------------------------------------------------------
# 5. ESTABILIDADE EM RELAÇÃO AO DIA 0
# -----------------------------------------------------------------------------
ref0 <- subset(par_l, Dias == 0, c(Corrida, Amax, lambda_max_nm, FWHM_nm))
names(ref0)[-1] <- paste0(names(ref0)[-1], "_0")
est <- merge(subset(par_l, Dias > 0), ref0, by = "Corrida", sort = FALSE)
est$Retencao_pct    <- 100 * est$Amax / est$Amax_0
est$Delta_lambda_nm <- est$lambda_max_nm - est$lambda_max_nm_0
est$Delta_FWHM_pct  <- 100 * (est$FWHM_nm / est$FWHM_nm_0 - 1)
est$Avaliacao <- ifelse(est$Retencao_pct >= P$retencao_min_pct & abs(est$Delta_lambda_nm) <= P$delta_lambda_max_nm &
                          est$Delta_FWHM_pct <= P$delta_FWHM_max_pct, "Estável", "Alteração")
est <- est[order(match(est$Corrida, ordem_c), est$Data), ]

# Resumo por data e testes pareados contra o dia 0
resumo_data <- do.call(rbind, lapply(sort(unique(est$Dias)), function(d) {
  s <- subset(est, Dias == d)
  tA <- if (nrow(s) >= 3) t.test(s$Amax, s$Amax_0, paired = TRUE) else NULL
  wA <- if (nrow(s) >= 3) suppressWarnings(wilcox.test(s$Amax, s$Amax_0, paired = TRUE, exact = FALSE)) else NULL
  tL <- if (nrow(s) >= 3 && sd(s$Delta_lambda_nm) > 0) t.test(s$lambda_max_nm, s$lambda_max_nm_0, paired = TRUE) else NULL
  data.frame(Data = format(s$Data[1], "%d/%m/%Y"), Dias = d, n = nrow(s), Retencao_media = mean(s$Retencao_pct), Retencao_DP = sd(s$Retencao_pct),
             Retencao_min = min(s$Retencao_pct), Retencao_max = max(s$Retencao_pct), Delta_lambda_medio = mean(s$Delta_lambda_nm),
             Delta_FWHM_medio = mean(s$Delta_FWHM_pct), n_Estavel = sum(s$Avaliacao == "Estável"),
             t_pareado_Amax_p_valor = if (is.null(tA)) NA else tA$p.value, Wilcoxon_Amax_p_valor = if (is.null(wA)) NA else wA$p.value,
             t_pareado_lambda_p_valor = if (is.null(tL)) NA else tL$p.value)
}))

# Repetibilidade dos pontos centrais em cada data
centr <- subset(par_l, Tipo == "Central")
rep_c <- do.call(rbind, lapply(split(centr, centr$Dias), function(s)
  data.frame(Data = format(s$Data[1], "%d/%m/%Y"), Dias = s$Dias[1], n = nrow(s), Amax_media = mean(s$Amax), Amax_DP = sd(s$Amax),
             CV_pct = 100 * sd(s$Amax) / mean(s$Amax), lambda_medio = mean(s$lambda_max_nm), FWHM_medio = mean(s$FWHM_nm), FWHM_DP = sd(s$FWHM_nm))))
cv_ref <- rep_c$CV_pct[rep_c$Dias == 0]

# Tendência temporal por corrida (retenção × dias), quando há >= 3 datas (incluindo o dia 0)
tend <- do.call(rbind, lapply(split(par_l, par_l$Corrida), function(s) {
  if (nrow(s) < 3) return(NULL)
  s$Ret <- 100 * s$Amax / s$Amax[s$Dias == 0]
  f <- lm(Ret ~ Dias, data = s); cf <- summary(f)$coefficients
  inc <- cf["Dias", 1]; t90 <- if (inc < 0) (P$retencao_min_pct - cf[1, 1]) / inc else NA
  data.frame(Corrida = s$Corrida[1], n_datas = nrow(s), Inclinacao_pct_por_dia = inc, EP = cf["Dias", 2],
             p_valor = if (nrow(s) > 2) cf["Dias", 4] else NA, Tempo_ate_90pct_dias = t90)
}))
if (!is.null(tend)) tend <- tend[order(match(tend$Corrida, ordem_c)), ]

# Relação da estabilidade (última data com todas as corridas do BBD) com as condições de síntese
d_ult <- max(subset(est, Corrida %in% matriz$Corrida[matriz$Tipo != "pH natural (controle)"])$Dias)
ult <- subset(est, Dias == d_ult & Tipo != "pH natural (controle)")
mod_fat <- NULL
if (nrow(ult) >= 8) {
  mod_fat <- lapply(c(Delta_lambda_nm = "Delta_lambda_nm", Retencao_pct = "Retencao_pct", Delta_FWHM_pct = "Delta_FWHM_pct"), function(y) {
    f <- lm(as.formula(paste(y, "~ x1 + x2 + x3")), data = ult); cf <- summary(f)$coefficients
    data.frame(Resposta = y, Termo = c("b0", "x1 (pH)", "x2 (AgNO3)", "x3 (EAG)"), Coeficiente = cf[, 1], Erro_padrao = cf[, 2],
               p_valor = cf[, 4], R2 = summary(f)$r.squared, row.names = NULL) })
  mod_fat <- do.call(rbind, mod_fat)
  cor_R <- cor.test(ult$R_e_Ag, ult$Delta_lambda_nm, method = "spearman", exact = FALSE)
}
cat(sp("Última data com todas as corridas: %d dias | retenção média %.1f %% | %d de %d estáveis\n", d_ult,
       mean(ult$Retencao_pct), sum(ult$Avaliacao == "Estável"), nrow(ult)))


# -----------------------------------------------------------------------------
# 6. FIGURAS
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
rot_dia <- function(d) paste(d, ifelse(d == 1, "dia", "dias"))
par_l$Dia_f <- factor(rot_dia(par_l$Dias), levels = rot_dia(sort(unique(par_l$Dias))))
est$Corrida <- factor(est$Corrida, levels = ordem_c); par_l$Corrida_f <- factor(par_l$Corrida, levels = ordem_c)
crit_txt <- sp("Critérios: retenção ≥ %.0f %%; |Δλmax| ≤ %.0f nm; ΔFWHM ≤ %.0f %%", P$retencao_min_pct, P$delta_lambda_max_nm, P$delta_FWHM_max_pct)

# S01 – espectros por corrida em cada data
lg <- do.call(rbind, lapply(seq_len(nrow(mapa_ok)), function(i) { m <- mapa_ok[i, ]; e <- espectros[[format(m$Data_leitura, "%Y-%m-%d")]]
  ok <- e$lambda_nm >= 300 & e$lambda_nm <= 699
  data.frame(Corrida = factor(m$Corrida, levels = ordem_c), lambda = e$lambda_nm[ok], A = as.numeric(e[[m$Scan]][ok]),
             Dia = factor(rot_dia(as.numeric(m$Data_leitura - data0)), levels = levels(par_l$Dia_f))) }))
p <- ggplot(lg, aes(lambda, A, colour = Dia)) + geom_line(linewidth = 0.5) + facet_wrap(~ Corrida, ncol = 6) +
  scale_colour_viridis_d(end = 0.85, name = NULL) + labs(x = "Comprimento de onda (nm)", y = "Absorbância (u.a.)") +
  theme(legend.position = "top", strip.text = element_text(size = 8), axis.text = element_text(size = 6.5))
salvar_gg(p, "S01_Espectros_por_corrida_ao_longo_do_tempo", 18, 15, "Espectros UV-Vis de cada corrida no dia da síntese e nas leituras de acompanhamento (branco: extrato).")

# S02 – retenção de Amax × tempo
r0 <- rbind(data.frame(Corrida = factor(ordem_c, levels = ordem_c), Dias = 0, Retencao_pct = 100), est[, c("Corrida", "Dias", "Retencao_pct")])
r0 <- subset(r0, Corrida %in% unique(as.character(est$Corrida)))
r0 <- merge(r0, matriz[, c("Corrida", "pH")], by = "Corrida"); r0$pH_f <- factor(paste("pH", fmt(r0$pH, 1)), levels = paste("pH", fmt(sort(unique(r0$pH)), 1)))
p <- ggplot(r0, aes(Dias, Retencao_pct, group = Corrida, colour = Corrida)) +
  annotate("rect", xmin = -Inf, xmax = Inf, ymin = 100 - 2 * cv_ref, ymax = 100 + 2 * cv_ref, fill = "grey85", alpha = 0.7) +
  geom_hline(yintercept = P$retencao_min_pct, linetype = "dashed", colour = "red") + geom_line() + geom_point(size = 1.8) +
  facet_wrap(~ pH_f) + labs(x = "Dias após a síntese", y = "Retenção de Amax (%)", colour = NULL,
                            subtitle = sp("Faixa cinza: ± 2 CV dos pontos centrais no dia 0 (± %.1f %%) – variação compatível com a repetibilidade", 2 * cv_ref)) +
  theme(legend.position = "right", legend.text = element_text(size = 7), plot.subtitle = element_text(size = 8.5))
salvar_gg(p, "S02_Retencao_Amax_vs_tempo", 18, 10.5, "Retenção de Amax ao longo do tempo, por pH de síntese. Linha tracejada: critério de 90 %.")

# S03 – mapas de calor
hm <- rbind(data.frame(Corrida = est$Corrida, Dia = rot_dia(est$Dias), v = est$Retencao_pct, Var = "Retenção de Amax (%)"),
            data.frame(Corrida = est$Corrida, Dia = rot_dia(est$Dias), v = est$Delta_lambda_nm, Var = "Δλmax (nm)"),
            data.frame(Corrida = est$Corrida, Dia = rot_dia(est$Dias), v = est$Delta_FWHM_pct, Var = "ΔFWHM (%)"))
hm$Dia <- factor(hm$Dia, levels = rot_dia(sort(unique(est$Dias))))
graf_hm <- function(var, pal, lim = NULL) ggplot(subset(hm, Var == var), aes(Dia, Corrida, fill = v)) + geom_tile(colour = "white") +
  geom_text(aes(label = fmt(v, 1)), size = 2.8) + scale_fill_distiller(palette = pal, direction = 1, name = var, limits = lim, labels = virg) +
  scale_y_discrete(limits = rev) + labs(x = NULL, y = NULL, title = var) + theme(legend.position = "none")
salvar_gg(graf_hm("Retenção de Amax (%)", "RdYlGn") , "S03_Mapa_retencao_Amax", 10, 13, "Retenção de Amax (%) por corrida e data.")
salvar_gg(graf_hm("Δλmax (nm)", "YlOrRd"), "S04_Mapa_deslocamento_lambda", 10, 13, "Deslocamento de λmax (nm) em relação ao dia 0 (positivo = para o vermelho).")
salvar_gg(graf_hm("ΔFWHM (%)", "YlOrRd"), "S05_Mapa_variacao_FWHM", 10, 13, "Variação da FWHM (%) em relação ao dia 0.")

# S06 – pontos centrais ao longo do tempo
rc_l <- rbind(data.frame(Dias = rep_c$Dias, m = rep_c$Amax_media, s = rep_c$Amax_DP, Var = "Amax"),
              data.frame(Dias = rep_c$Dias, m = rep_c$lambda_medio, s = 0, Var = "λmax (nm)"),
              data.frame(Dias = rep_c$Dias, m = rep_c$FWHM_medio, s = rep_c$FWHM_DP, Var = "FWHM (nm)"))
p <- ggplot(rc_l, aes(Dias, m)) + geom_line(colour = "#1f4e79") + geom_point(size = 2.4, colour = "#1f4e79") +
  geom_errorbar(aes(ymin = m - s, ymax = m + s), width = 0.3, colour = "#1f4e79") + facet_wrap(~ Var, scales = "free_y", ncol = 1) +
  geom_text(data = data.frame(Dias = rep_c$Dias, m = rep_c$Amax_media, Var = "Amax", lab = paste0("n = ", rep_c$n)), aes(label = lab), vjust = -1.2, size = 3) +
  scale_y_continuous(expand = expansion(mult = 0.2)) + labs(x = "Dias após a síntese", y = NULL)
salvar_gg(p, "S06_Pontos_centrais_ao_longo_do_tempo", 13, 15, "Pontos centrais: média ± DP de Amax, λmax e FWHM em cada data.")

# S07 – estabilidade × condições de síntese (última data com todas as corridas do BBD)
p <- ggplot(ult, aes(R_e_Ag, Delta_lambda_nm, colour = factor(pH), shape = Avaliacao)) +
  geom_hline(yintercept = P$delta_lambda_max_nm, linetype = "dashed", colour = "red") + geom_point(size = 3) +
  geom_text(aes(label = Corrida), vjust = -1, size = 2.8, show.legend = FALSE) +
  scale_colour_manual(values = c("7" = "#c00000", "8.5" = "#7f6000", "10" = "#1f4e79"), labels = function(x) paste("pH", sub("\\.", ",", x)), name = NULL) +
  scale_shape_manual(values = c("Estável" = 16, "Alteração" = 17), name = NULL) + scale_x_log10(labels = virg) +
  labs(x = "R (e⁻ doáveis / Ag⁺) – escala log", y = sp("Δλmax após %d dias (nm)", d_ult), subtitle = crit_txt) + theme(legend.position = "top", plot.subtitle = element_text(size = 8.5))
salvar_gg(p, "S07_Deslocamento_vs_R_e_pH", 16, 11.5, sp("Deslocamento de λmax após %d dias em função da razão R (e⁻/Ag⁺) e do pH de síntese.", d_ult))

# S08 – retenção e Δλ na última data, por corrida
u2 <- ult; u2$Corrida <- factor(u2$Corrida, levels = ordem_c)
p <- ggplot(u2, aes(Corrida, Retencao_pct, fill = Avaliacao)) + geom_col(width = 0.7) +
  geom_hline(yintercept = c(P$retencao_min_pct, 100), linetype = c("dashed", "solid")) +
  geom_text(aes(label = paste0(fmt(Retencao_pct, 0), "\n", ifelse(Delta_lambda_nm > 0, "+", ""), fmt(Delta_lambda_nm, 0), " nm")), vjust = -0.2, size = 2.4) +
  scale_fill_manual(values = c("Estável" = "#548235", "Alteração" = "#c55a11"), name = NULL) + scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
  labs(x = NULL, y = sp("Retenção de Amax após %d dias (%%)", d_ult), subtitle = "Rótulos: retenção (%) e Δλmax (nm)") +
  theme(axis.text.x = element_text(angle = 90, vjust = 0.5), legend.position = "top")
salvar_gg(p, "S08_Avaliacao_ultima_leitura", 17, 10.5, sp("Retenção de Amax e deslocamento de λmax de cada corrida após %d dias.", d_ult))


# -----------------------------------------------------------------------------
# 7. TABELAS EM EXCEL
# -----------------------------------------------------------------------------
arred <- function(df, d = 5) { df <- as.data.frame(df); for (k in names(df)) { if (inherits(df[[k]], "Date")) df[[k]] <- format(df[[k]], "%d/%m/%Y")
  if (is.numeric(df[[k]])) df[[k]] <- round(df[[k]], d) }; df }
lst <- list(Parametros_por_leitura = arred(par_l[, setdiff(names(par_l), c("Dia_f", "Corrida_f"))]), Estabilidade = arred(est),
            Resumo_por_data = arred(resumo_data), Pontos_centrais = arred(rep_c), Mapa_scans = arred(mapa))
if (!is.null(tend)) lst$Tendencia_por_corrida <- arred(tend)
if (!is.null(mod_fat)) lst$Estabilidade_vs_fatores <- arred(mod_fat)
write_xlsx(lst, file.path(pasta_tab, "Resultados_Estabilidade_BBD.xlsx"))


# -----------------------------------------------------------------------------
# 8. RELATÓRIO EM WORD
# -----------------------------------------------------------------------------
tab_doc <- function(df, dig = 3) { df <- as.data.frame(df)
  for (k in names(df)) { if (inherits(df[[k]], "Date")) df[[k]] <- format(df[[k]], "%d/%m/%Y")
    if (is.logical(df[[k]])) df[[k]] <- ifelse(df[[k]], "Sim", "Não")
    if (is.numeric(df[[k]])) { d <- if (k == "pH") 1 else if (all(abs(df[[k]] - round(df[[k]])) < 1e-9, na.rm = TRUE)) 0 else dig
      df[[k]] <- ifelse(is.na(df[[k]]), "", if (grepl("p_valor", k)) fmtp(df[[k]]) else fmt(df[[k]], d)) } }
  names(df) <- gsub("_", " ", names(df)); df }
par_t <- function(doc, txt) body_add_par(doc, txt, style = "Normal")
legenda <- function(doc, txt) body_add_fpar(doc, fpar(ftext(txt, fp_text(italic = TRUE, font.size = 9)), fp_p = fp_par(text.align = "justify")))
alt_ult <- subset(ult, Avaliacao != "Estável")
pH7 <- subset(ult, pH == 7); pH10 <- subset(ult, pH == 10)

doc <- read_docx()
doc <- body_add_fpar(doc, fpar(ftext("Relatório – Estabilidade das AgNPs do planejamento Box-Behnken (síntese verde com extrato aquoso de folhas de jamelão)",
                                     fp_text(bold = TRUE, font.size = 15, color = "#1F4E79")), fp_p = fp_par(text.align = "center", padding.bottom = 6)))
doc <- par_t(doc, sp("Gerado automaticamente pelo script R em %s. Dados: %s. Leituras incluídas: %s.", format(Sys.time(), "%d/%m/%Y %H:%M"), arquivo_dados,
                     paste(sp("%s (%d dias)", format(datas, "%d/%m/%Y"), as.numeric(datas - data0)), collapse = "; ")))

doc <- body_add_par(doc, "Objetivo e delineamento", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Avaliar a estabilidade coloidal das AgNPs obtidas nas 17 corridas do planejamento Box-Behnken e no ensaio em pH natural (E18), sintetizadas em %s,",
  "por meio de leituras UV-Vis repetidas ao longo do tempo. As dispersões foram mantidas nas condições: %s. O acompanhamento prevê leituras mensais por seis meses;",
  "este relatório é refeito automaticamente a cada nova leitura incluída na planilha de entrada."), format(data0, "%d/%m/%Y"), P$armazenamento))

doc <- body_add_par(doc, "Obtenção e extração dos dados", style = "heading 1")
doc <- par_t(doc, paste(
  "Em cada data, 50 µL de cada dispersão foram diluídos em 3,50 mL de água destilada (cubeta de quartzo de 1 cm; fator de diluição 71) e lidos de 700 a 300 nm (1 nm),",
  "com o equipamento zerado com o extrato no mesmo pH e concentração da corrida (branco de matriz). Os arquivos do espectrofotômetro foram consolidados na planilha de entrada,",
  "uma aba por data; a aba Leituras relaciona cada scan à corrida. Parâmetros extraídos com o mesmo procedimento do planejamento: linha de base = média 650–690 nm;",
  "Amax = máximo do espectro corrigido entre 350 e 600 nm; λmax = posição do máximo; FWHM por interpolação linear em Amax/2; área 350–550 nm."))
doc <- par_t(doc, sp(paste("Indicadores de estabilidade, em relação ao dia da síntese: retenção de Amax = 100·Amax(t)/Amax(0); Δλmax = λmax(t) − λmax(0) (positivo = deslocamento para o vermelho,",
  "associado a crescimento ou agregação); ΔFWHM = 100·[FWHM(t)/FWHM(0) − 1] (alargamento = maior polidispersão). %s → 'Estável'; caso contrário, 'Alteração'."), crit_txt))
if (nrow(provisorios) > 0) {
  doc <- body_add_fpar(doc, fpar(ftext(sp("ATENÇÃO: %d linha(s) do mapa scan → corrida estão marcadas como PROVISÓRIAS e devem ser conferidas no caderno de laboratório:", nrow(provisorios)),
                                       fp_text(bold = TRUE, color = "#C00000", font.size = 10))))
  doc <- body_add_table(doc, tab_doc(provisorios[, c("Data_leitura", "Scan", "Corrida", "Status")]), style = "table_template")
  doc <- legenda(doc, "Tabela 1. Linhas provisórias do mapa de scans.")
}

doc <- body_add_par(doc, "Resultados por data", style = "heading 1")
doc <- body_add_table(doc, tab_doc(resumo_data[, c("Data", "Dias", "n", "Retencao_media", "Retencao_DP", "Retencao_min", "Retencao_max", "Delta_lambda_medio", "Delta_FWHM_medio", "n_Estavel", "t_pareado_Amax_p_valor")], 1), style = "table_template")
doc <- legenda(doc, "Tabela 2. Resumo por data (retenção em %, Δλmax em nm, ΔFWHM em %; teste t pareado de Amax contra o dia 0).")
doc <- body_add_table(doc, tab_doc(rep_c, 3), style = "table_template")
doc <- legenda(doc, "Tabela 3. Repetibilidade dos pontos centrais em cada data.")
doc <- par_t(doc, sp(paste(
  "Repetibilidade: o CV de Amax dos pontos centrais foi de %s %% a %s %% entre as datas; variações de Amax da ordem de ±%s %% (2 CV) estão dentro da variabilidade de preparo e leitura",
  "e não devem ser interpretadas como instabilidade."), fmt(min(rep_c$CV_pct), 1), fmt(max(rep_c$CV_pct), 1), fmt(2 * cv_ref, 1)))

doc <- body_add_par(doc, sp("Avaliação após %d dias", d_ult), style = "heading 1")
su <- subset(est, Dias == d_ult)
t4 <- data.frame(Corrida = as.character(su$Corrida), pH = fmt(su$pH, 1), `Amax d0` = fmt(su$Amax_0, 3), `Amax` = fmt(su$Amax, 3), `Ret. (%)` = fmt(su$Retencao_pct, 1),
                 `λmax d0` = fmt(su$lambda_max_nm_0, 0), `λmax` = fmt(su$lambda_max_nm, 0), `Δλ (nm)` = fmt(su$Delta_lambda_nm, 0),
                 `ΔFWHM (%)` = fmt(su$Delta_FWHM_pct, 1), `Avaliação` = su$Avaliacao, check.names = FALSE)
doc <- body_add_table(doc, t4, style = "table_template")
doc <- legenda(doc, sp("Tabela 4. Estabilidade de cada corrida após %d dias.", d_ult))
s_ult <- resumo_data[resumo_data$Dias == d_ult, ]
doc <- par_t(doc, sp(paste(
  "Após %d dias, a retenção média de Amax foi %s %% (faixa %s–%s %%) e %d de %d corridas foram classificadas como estáveis.",
  "%s",
  "Em média, λmax deslocou-se %s nm para o vermelho e a FWHM variou %s %%, indicando leve crescimento das partículas ao longo da primeira semana.",
  "Parte do deslocamento pode ter origem instrumental (sessões diferentes), o que será esclarecido com as leituras mensais e com um padrão de verificação de comprimento de onda."),
  d_ult, fmt(s_ult$Retencao_media, 1), fmt(s_ult$Retencao_min, 1), fmt(s_ult$Retencao_max, 1), s_ult$n_Estavel, s_ult$n,
  if (!is.na(s_ult$t_pareado_Amax_p_valor) && s_ult$t_pareado_Amax_p_valor < P$alfa && s_ult$Retencao_media > 100)
    sp("Não houve perda de absorbância: Amax aumentou ligeiramente em relação ao dia 0 (teste t pareado: p %s), o que é compatível com a continuação lenta da redução do Ag⁺ residual durante o armazenamento (no estudo cinético, a reação atinge ~91 %% do platô aos 80 min), e não com perda de partículas.", fmtpe(s_ult$t_pareado_Amax_p_valor))
  else if (!is.na(s_ult$t_pareado_Amax_p_valor) && s_ult$t_pareado_Amax_p_valor < P$alfa)
    sp("Houve redução estatisticamente significativa de Amax em relação ao dia 0 (teste t pareado: p %s).", fmtpe(s_ult$t_pareado_Amax_p_valor))
  else sp("Amax não diferiu significativamente do dia 0 (teste t pareado: p %s): não houve perda de nanopartículas em suspensão.", fmtpe(s_ult$t_pareado_Amax_p_valor)), fmt(s_ult$Delta_lambda_medio, 1), fmt(s_ult$Delta_FWHM_medio, 1)))
if (nrow(alt_ult) > 0) {
  todos_pH7 <- all(alt_ult$pH == 7)
  doc <- par_t(doc, sp(paste(
    "Corridas com alteração: %s. %s O deslocamento para o vermelho com alargamento da banda indica crescimento/agregação parcial das partículas.",
    "Deslocamento médio de λmax por pH de síntese: pH 7,0 = %s nm; pH 10,0 = %s nm (Figura S07)."),
    paste(sp("%s (pH %.1f; R = %.2f; FWHM no dia 0 = %.0f nm; Δλmax = +%.0f nm; ΔFWHM = %.1f %%)", alt_ult$Corrida, alt_ult$pH, alt_ult$R_e_Ag, alt_ult$FWHM_nm_0,
               alt_ult$Delta_lambda_nm, alt_ult$Delta_FWHM_pct), collapse = "; "),
    if (todos_pH7) "Todas foram sintetizadas em pH 7,0, condição que já produzia bandas largas (partículas maiores/mais polidispersas) no dia 0 e menor proteção superficial pelos fenolatos do extrato." else "",
    fmt(mean(pH7$Delta_lambda_nm), 1), fmt(mean(pH10$Delta_lambda_nm), 1)))
}
if (!is.null(mod_fat)) {
  mf <- mod_fat; mf$Resposta <- c(Delta_lambda_nm = "Δλmax", Retencao_pct = "Retenção", Delta_FWHM_pct = "ΔFWHM")[mf$Resposta]
  doc <- body_add_table(doc, tab_doc(mf, 3), style = "table_template")
  doc <- legenda(doc, sp("Tabela 5. Relação exploratória entre a estabilidade após %d dias e os fatores do planejamento (modelo linear em variáveis codificadas).", d_ult))
  doc <- par_t(doc, sp("Correlação de Spearman entre R (e⁻/Ag⁺) e Δλmax: ρ = %s (p %s). A análise é exploratória: com uma única leitura de estabilidade por corrida e deslocamentos de poucos nanômetros, as tendências devem ser confirmadas com as leituras mensais.",
                       fmt(unname(cor_R$estimate), 3), fmtpe(cor_R$p.value)))
}
if (!is.null(tend)) {
  doc <- body_add_par(doc, "Tendência temporal", style = "heading 1")
  doc <- body_add_table(doc, tab_doc(tend, 3), style = "table_template")
  doc <- legenda(doc, "Tabela 6. Inclinação da retenção de Amax ao longo do tempo (regressão linear; corridas com ≥ 3 datas) e tempo estimado para atingir 90 % de retenção (apenas quando a inclinação é negativa).")
  doc <- par_t(doc, "Com poucas datas e intervalo curto, as inclinações são imprecisas (ver erro-padrão e p-valor) e as extrapolações de tempo até 90 % não devem ser usadas como prazo de validade; a estimativa ganha significado a partir de três ou mais leituras mensais.")
}
e18 <- subset(par_l, Corrida == "E18")
doc <- body_add_par(doc, "Ensaio em pH natural (E18) – importância do meio alcalino", style = "heading 1")
if (nrow(e18) > 1) {
  e18u <- subset(est, Corrida == "E18"); e18u <- e18u[which.max(e18u$Dias), ]
  cu <- subset(est, Tipo == "Central" & Dias == e18u$Dias)
  doc <- par_t(doc, sp(paste(
    "No pH natural do extrato (4,9), as AgNPs já se formaram com banda larga e deslocada (λmax = %.0f nm; FWHM = %.0f nm no dia 0, contra %.0f nm e %.0f nm nos pontos centrais em pH 8,5).",
    "Após %d dias, a banda deslocou-se mais %.0f nm para o vermelho (λmax = %.0f nm) e alargou %.1f %% (FWHM = %.0f nm), enquanto os pontos centrais variaram %.1f nm e %.1f %% em média.",
    "A retenção de Amax foi de %.1f %%: a quantidade de prata em suspensão se manteve, mas as partículas cresceram/agregaram. O resultado confirma que o meio alcalino",
    "produz partículas menores, mais monodispersas e mais estáveis – em pH ácido os fenóis do extrato estão protonados, reduzem e estabilizam menos a superfície."),
    e18u$lambda_max_nm_0, e18u$FWHM_nm_0, mean(subset(par_l, Tipo == "Central" & Dias == 0)$lambda_max_nm), mean(subset(par_l, Tipo == "Central" & Dias == 0)$FWHM_nm),
    e18u$Dias, e18u$Delta_lambda_nm, e18u$lambda_max_nm, e18u$Delta_FWHM_pct, e18u$FWHM_nm, mean(cu$Delta_lambda_nm), mean(cu$Delta_FWHM_pct), e18u$Retencao_pct))
} else doc <- par_t(doc, "O ensaio em pH natural (E18) ainda não possui leitura de acompanhamento.")

doc <- body_add_par(doc, "Figuras", style = "heading 1")
for (f in lista_fig) { w <- min(16, f$larg); h <- w * f$alt / f$larg
  doc <- body_add_img(doc, src = file.path(pasta_fig, paste0(f$nome, ".", formatos_figura[1])), width = w / 2.54, height = h / 2.54, style = "centered")
  doc <- legenda(doc, sp("Figura %s. %s", sub("_.*", "", f$nome), f$legenda)) }
doc <- body_add_par(doc, "Reprodutibilidade", style = "heading 1")
doc <- par_t(doc, paste("Análise executada com", R.version.string, "| pacotes:", paste(sprintf("%s %s", pacotes, sapply(pacotes, function(p) as.character(packageVersion(p)))), collapse = "; "), "."))
print(doc, target = file.path(pasta_saida, "Relatorio_Estabilidade_BBD.docx"))

sink(file.path(pasta_saida, "Resumo_console.txt"))
print(resumo_data); print(rep_c); print(est); if (!is.null(tend)) print(tend); if (!is.null(mod_fat)) { print(mod_fat); print(cor_R) }
print(sessionInfo()); sink()

cat("\n=====================================================================\n")
cat("CONCLUÍDO. Resultados em:\n", pasta_saida, "\n - Relatorio_Estabilidade_BBD.docx\n - Tabelas/Resultados_Estabilidade_BBD.xlsx\n - Figuras/ (",
    length(lista_fig), " figuras)\n", sep = "")
if (nrow(provisorios) > 0) cat("ATENÇÃO:", nrow(provisorios), "linha(s) PROVISÓRIA(S) no mapa de scans – conferir no caderno.\n")
cat("=====================================================================\n")
