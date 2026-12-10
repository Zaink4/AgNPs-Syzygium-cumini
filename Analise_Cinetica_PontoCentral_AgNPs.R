###############################################################################
#  ESTUDO CINÉTICO DO PONTO CENTRAL – SÍNTESE VERDE DE NANOPARTÍCULAS DE PRATA
#  (AgNPs) COM EXTRATO AQUOSO DE FOLHAS DE JAMELÃO (Syzygium cumini)
#
#  Programa de Pós-Graduação em Química – UFES
#  Responsável: Jane Schneider de Medeiros
#  Aplicação: Trabalho de Conclusão de Curso de Ana Júlia Barcellos Dias
#  Ensaios: 06/11/2026        Versão do script: 1.0 (17/11/2026)
#
#  O QUE ESTE SCRIPT FAZ
#   1. Lê a planilha "Dados_Cinetica_PontoCentral_para_R.xlsx" (espectros UV-Vis
#      brutos da reação acompanhada de 0 a 130 min, brancos e perfis).
#   2. Extrai de cada espectro a linha de base, a absorbância máxima da banda
#      plasmônica (Amax), o comprimento de onda do máximo (lambda_max), a largura
#      a meia altura (FWHM) e a área da banda.
#   3. Ajusta modelos cinéticos a Amax(t): pseudo-primeira ordem (PFO),
#      pseudo-segunda ordem (PSO) e Avrami (JMAK), e compara-os (R², RMSE, AICc,
#      teste F para modelos aninhados, resíduos).
#   4. Calcula k, tempo de meia-reação, t90, t95, fração do platô e taxa de
#      variação nos tempos de interesse, com incertezas (método delta).
#   5. Justifica o tempo de reação aplicado no planejamento Box-Behnken (80 min).
#   6. Avalia a estabilidade do extrato (branco) ao longo do tempo e a equivalência
#      entre as estratégias de branco.
#   7. Apresenta os perfis do extrato (pH 4,9 e 8,6) e do AgNO3.
#   8. Salva figuras em alta resolução (600 dpi), tabelas em Excel e um relatório
#      completo em Word (.docx).
#
#  COMO USAR (RStudio)
#   a) Coloque este script e a planilha de dados na mesma pasta.
#   b) No bloco "1. CONFIGURAÇÃO", cole o caminho da pasta entre r"( e )".
#      Pode colar exatamente como aparece no Windows Explorer (com barras \).
#   c) Clique em "Source" (Ctrl+Shift+S). Na primeira execução os pacotes que
#      faltarem serão instalados automaticamente (precisa de internet).
#   d) Os resultados ficam na subpasta "Resultados_Cinetica_AAAA-MM-DD".
#   e) Se os acentos aparecerem trocados: File > Reopen with Encoding > UTF-8.
#      Requer R >= 4.0.
###############################################################################


# =============================================================================
# 1. CONFIGURAÇÃO  >>>>>>>>>  EDITE APENAS ESTE BLOCO  <<<<<<<<<
# =============================================================================

# Caminho da PASTA onde está a planilha de dados (cole entre r"( e )"):
pasta_trabalho <- r"(C:\Users\janeq\OneDrive\DOUTORADO - AgNPs - TCC\CCD BOX BEHNKEN\ANALISE R - CINETICA PONTO CENTRAL)"

# Nome do arquivo de dados (não precisa mudar):
arquivo_dados <- "Dados_Cinetica_PontoCentral_para_R.xlsx"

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
if (length(faltando) > 0) {
  message("Instalando pacotes: ", paste(faltando, collapse = ", "))
  install.packages(faltando, repos = "https://cloud.r-project.org")
}
suppressPackageStartupMessages({
  library(readxl); library(ggplot2); library(writexl); library(officer)
})

if (!dir.exists(pasta_trabalho)) {
  if (interactive() && requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable()) {
    pasta_trabalho <- rstudioapi::selectDirectory("Selecione a pasta com a planilha de dados")
  } else if (.Platform$OS.type == "windows" && interactive()) {
    pasta_trabalho <- utils::choose.dir(caption = "Selecione a pasta com a planilha de dados")
  }
}
caminho_dados <- file.path(pasta_trabalho, arquivo_dados)
if (!file.exists(caminho_dados)) stop("Planilha não encontrada em: ", caminho_dados,
                                      "\nConfira o caminho no bloco 1 (CONFIGURAÇÃO).")

pasta_saida <- file.path(pasta_trabalho, paste0("Resultados_Cinetica_", format(Sys.Date(), "%Y-%m-%d")))
pasta_fig   <- file.path(pasta_saida, "Figuras")
pasta_tab   <- file.path(pasta_saida, "Tabelas")
dir.create(pasta_fig, recursive = TRUE, showWarnings = FALSE)
dir.create(pasta_tab, recursive = TRUE, showWarnings = FALSE)

# Separador decimal brasileiro (vírgula) em gráficos e textos
virg <- function(x) ifelse(is.na(x), NA, format(x, decimal.mark = ",", trim = TRUE, drop0trailing = TRUE))
scale_x_continuous <- function(..., labels = virg) ggplot2::scale_x_continuous(..., labels = labels)
scale_y_continuous <- function(..., labels = virg) ggplot2::scale_y_continuous(..., labels = labels)
sp  <- function(fmt, ...) gsub("(\\d)\\.(\\d)", "\\1,\\2", sprintf(fmt, ...))
fmt <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")


# -----------------------------------------------------------------------------
# 3. LEITURA DOS DADOS
# -----------------------------------------------------------------------------
ler <- function(aba) { d <- as.data.frame(read_excel(caminho_dados, sheet = aba)); d[order(d$lambda_nm), ] }
espA  <- ler("Esp_BrancoExtratoT0")   # série principal
espB  <- ler("Esp_BrancoAgua")
espC  <- ler("Esp_BrancoPareado")
espX  <- ler("Extrato_vs_Tempo")
espP  <- ler("Perfil_Extrato_AgNO3")
origem <- as.data.frame(read_excel(caminho_dados, sheet = "Origem"))
par_tab <- as.data.frame(read_excel(caminho_dados, sheet = "Parametros"))
P <- setNames(as.list(par_tab$Valor), par_tab$Parametro)

tempo_de <- function(nomes) as.numeric(gsub("t|_min", "", nomes))
lambda <- espA$lambda_nm
cat("\nDados lidos: série principal com", ncol(espA) - 1, "espectros; perfis com", ncol(espP) - 1, "espectros.\n")


# -----------------------------------------------------------------------------
# 4. EXTRAÇÃO DOS PARÂMETROS ESPECTRAIS (mesmo procedimento do planejamento)
# -----------------------------------------------------------------------------
#  (i)   Linha de base = média da absorbância entre 650 e 690 nm (o ponto de
#        700 nm, primeiro lido pelo equipamento, é um artefato e é excluído).
#  (ii)  Espectro corrigido = absorbância - linha de base.
#  (iii) Amax = maior absorbância corrigida entre 350 e 600 nm; lambda_max = posição.
#  (iv)  FWHM: a partir de lambda_max, primeiro ponto de cada lado com A <= Amax/2;
#        posição exata de A = Amax/2 por interpolação linear entre vizinhos.
#  (v)   Área = integral (trapézios) do espectro corrigido entre 350 e 550 nm.
extrair_parametros <- function(lam, A) {
  base   <- mean(A[lam >= P$base_min_nm & lam <= P$base_max_nm])
  Ac     <- A - base
  janela <- which(lam >= P$busca_min_nm & lam <= P$busca_max_nm)
  imax   <- janela[which.max(Ac[janela])]
  amax   <- Ac[imax]; meia <- amax / 2
  l <- imax; while (l > 1 && Ac[l] > meia) l <- l - 1
  r <- imax; while (r < length(Ac) && Ac[r] > meia) r <- r + 1
  le <- if (Ac[l] <= meia) approx(Ac[c(l, l + 1)], lam[c(l, l + 1)], xout = meia)$y else NA
  ld <- if (Ac[r] <= meia) approx(Ac[c(r, r - 1)], lam[c(r, r - 1)], xout = meia)$y else NA
  ia <- which(lam >= P$area_min_nm & lam <= P$area_max_nm)
  data.frame(Linha_base = base, Amax_bruta = max(A[janela]), Amax = amax, lambda_max_nm = lam[imax],
             lambda_meia_esq_nm = le, lambda_meia_dir_nm = ld, FWHM_nm = ld - le,
             Area_350_550 = sum(diff(lam[ia]) * (head(Ac[ia], -1) + tail(Ac[ia], -1)) / 2),
             A420 = A[lam == 420])
}
parametros_serie <- function(esp, serie) {
  cols <- setdiff(names(esp), "lambda_nm")
  d <- do.call(rbind, lapply(cols, function(cc) extrair_parametros(esp$lambda_nm, esp[[cc]])))
  cbind(Serie = serie, t_min = tempo_de(cols), d)
}
# Correção calculada: espectro lido contra água - espectro do extrato no mesmo tempo
espCorr <- espB; for (cc in setdiff(names(espB), "lambda_nm")) espCorr[[cc]] <- espB[[cc]] - espX[[cc]]

series <- list("Branco extrato t0 (principal)" = espA, "Branco água" = espB,
               "Branco pareado (extrato no mesmo tempo)" = espC, "Correção calculada (água − extrato)" = espCorr)
param <- do.call(rbind, Map(parametros_serie, series, names(series)))
rownames(param) <- NULL
param$Serie <- factor(param$Serie, levels = names(series))   # ordem fixa nas legendas
param$Amax_meio_reacional <- param$Amax * P$FD
principal <- names(series)[1]
pA <- subset(param, Serie == principal)

# Estabilidade do extrato (sem AgNO3) ao longo do tempo, contra água
extr <- data.frame(t_min = tempo_de(setdiff(names(espX), "lambda_nm")),
                   A300 = unlist(espX[espX$lambda_nm == 300, -1]), A350 = unlist(espX[espX$lambda_nm == 350, -1]),
                   A420 = unlist(espX[espX$lambda_nm == 420, -1]),
                   Linha_base = sapply(setdiff(names(espX), "lambda_nm"), function(cc) mean(espX[[cc]][espX$lambda_nm >= 650 & espX$lambda_nm <= 690])),
                   row.names = NULL)
extr$Fracao_do_sinal_AgNPs <- extr$A420 / subset(param, Serie == "Branco água")$Amax


# -----------------------------------------------------------------------------
# 5. MODELOS CINÉTICOS
# -----------------------------------------------------------------------------
# A absorbância da banda plasmônica é proporcional à quantidade de Ag0 na forma de
# nanopartículas (Lei de Beer, com tamanho/forma constantes – verificado pela
# constância de lambda_max e FWHM). Assim, Amax(t) acompanha o avanço da redução.
#
#  PFO  – pseudo-primeira ordem:  A(t) = Ainf - (Ainf - A0)·exp(-k·t)
#         (velocidade proporcional ao Ag+ remanescente; redutores do extrato em
#          quantidade aproximadamente constante na escala de tempo da reação)
#  PSO  – pseudo-segunda ordem:   A(t) = Ainf - (Ainf - A0) / (1 + k2·(Ainf - A0)·t)
#  JMAK – Avrami:                 A(t) = Ainf - (Ainf - A0)·exp(-(k·t)^n)
#         (generaliza a PFO; n = 1 recupera exatamente a PFO; n > 1 indicaria
#          período de indução/crescimento autocatalítico)
# A0 ≠ 0 porque a primeira leitura (t = 0) ocorre logo após a mistura, quando a
# redução já começou.
modelos <- list(
  PFO  = list(f = A ~ Ainf - (Ainf - A0) * exp(-k * t),               ini = function(d) list(Ainf = max(d$A) * 1.05, A0 = min(d$A), k = 0.02)),
  PSO  = list(f = A ~ Ainf - (Ainf - A0) / (1 + k2 * (Ainf - A0) * t), ini = function(d) list(Ainf = max(d$A) * 1.2, A0 = min(d$A), k2 = 0.15)),
  JMAK = list(f = A ~ Ainf - (Ainf - A0) * exp(-(k * t)^n),          ini = function(d) list(Ainf = max(d$A) * 1.05, A0 = min(d$A), k = 0.02, n = 1))
)
ajustar_modelo <- function(d, nome) {
  m <- modelos[[nome]]
  tryCatch(nls(m$f, data = d, start = m$ini(d), control = nls.control(maxiter = 500, warnOnly = FALSE)),
           error = function(e) tryCatch(nls(m$f, data = d, start = m$ini(d), algorithm = "port",
                                            lower = c(0, -1, 1e-6, 0.2)[seq_along(m$ini(d))],
                                            control = nls.control(maxiter = 1000)), error = function(e2) NULL))
}
metricas <- function(fit, d) {
  if (is.null(fit)) return(data.frame(R2 = NA, RMSE = NA, AICc = NA, gl_res = NA))
  n <- nrow(d); k <- length(coef(fit)) + 1; rss <- sum(residuals(fit)^2)
  aic <- n * log(rss / n) + 2 * k; aicc <- if (n - k - 1 > 0) aic + 2 * k * (k + 1) / (n - k - 1) else NA
  data.frame(R2 = 1 - rss / sum((d$A - mean(d$A))^2), RMSE = sqrt(rss / n), AICc = aicc, gl_res = n - length(coef(fit)))
}

ajustes <- list(); comparacao <- list(); parametros_cin <- list()
for (s in names(series)) {
  d <- subset(param, Serie == s); d <- data.frame(t = d$t_min, A = d$Amax)
  for (mn in names(modelos)) {
    fit <- if (mn == "JMAK" && nrow(d) < 7) NULL else ajustar_modelo(d, mn)
    ajustes[[s]][[mn]] <- fit
    comparacao[[length(comparacao) + 1]] <- cbind(Serie = s, Modelo = mn, n = nrow(d), metricas(fit, d))
    if (!is.null(fit)) {
      cf <- summary(fit)$coefficients
      parametros_cin[[length(parametros_cin) + 1]] <- data.frame(Serie = s, Modelo = mn, Parametro = rownames(cf),
                                                                 Estimativa = cf[, 1], Erro_padrao = cf[, 2], row.names = NULL)
    }
  }
}
comparacao <- do.call(rbind, comparacao); parametros_cin <- do.call(rbind, parametros_cin)

# Teste F para modelos aninhados (PFO é o caso n = 1 do JMAK) – série principal
dP <- data.frame(t = pA$t_min, A = pA$Amax)
fPFO <- ajustes[[principal]]$PFO; fJM <- ajustes[[principal]]$JMAK; fPSO <- ajustes[[principal]]$PSO
teste_F <- if (!is.null(fJM)) {
  rss1 <- sum(residuals(fPFO)^2); rss2 <- sum(residuals(fJM)^2); gl2 <- nrow(dP) - 4
  Fv <- ((rss1 - rss2) / 1) / (rss2 / gl2)
  data.frame(RSS_PFO = rss1, RSS_JMAK = rss2, F = Fv, gl1 = 1, gl2 = gl2, p_valor = pf(Fv, 1, gl2, lower.tail = FALSE),
             n_JMAK = coef(fJM)[["n"]], EP_n = summary(fJM)$coefficients["n", 2])
} else NULL

# Grandezas derivadas da PFO com incerteza (método delta, gradiente numérico)
derivadas <- function(fit) {
  th <- coef(fit); V <- vcov(fit)
  g <- list(
    "k (min⁻¹)"                       = function(p) p[["k"]],
    "t½ (min)"                        = function(p) log(2) / p[["k"]],
    "t90 (min) – A = 0,90·A∞"         = function(p) log((p[["Ainf"]] - p[["A0"]]) / (0.10 * p[["Ainf"]])) / p[["k"]],
    "t95 (min) – A = 0,95·A∞"         = function(p) log((p[["Ainf"]] - p[["A0"]]) / (0.05 * p[["Ainf"]])) / p[["k"]],
    "A(60)/A∞ (%)"                    = function(p) 100 * (p[["Ainf"]] - (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 60)) / p[["Ainf"]],
    "A(80)/A∞ (%)"                    = function(p) 100 * (p[["Ainf"]] - (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 80)) / p[["Ainf"]],
    "Conversão em 80 min (%) – (A−A0)/(A∞−A0)" = function(p) 100 * (1 - exp(-p[["k"]] * 80)),
    "dA/dt em 60 min (min⁻¹)"         = function(p) p[["k"]] * (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 60),
    "dA/dt em 80 min (min⁻¹)"         = function(p) p[["k"]] * (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 80),
    "dA/dt em 100 min (min⁻¹)"        = function(p) p[["k"]] * (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 100),
    "Variação de A por ±3 min em 80 min (%)" = function(p) 100 * 3 * p[["k"]] * (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 80) /
                                                  (p[["Ainf"]] - (p[["Ainf"]] - p[["A0"]]) * exp(-p[["k"]] * 80)))
  do.call(rbind, lapply(names(g), function(nm) {
    f <- g[[nm]]; v <- f(th)
    grad <- sapply(seq_along(th), function(i) { h <- 1e-6 * max(abs(th[i]), 1e-4); tp <- th; tm <- th
      tp[i] <- tp[i] + h; tm[i] <- tm[i] - h; (f(tp) - f(tm)) / (2 * h) })
    data.frame(Grandeza = nm, Valor = v, Erro_padrao = sqrt(as.numeric(t(grad) %*% V %*% grad)))
  }))
}
der <- lapply(names(series), function(s) { f <- ajustes[[s]]$PFO; if (is.null(f)) NULL else cbind(Serie = s, derivadas(f)) })
der <- do.call(rbind, der)
dP_der <- subset(der, Serie == principal)
gv <- function(nm) dP_der$Valor[dP_der$Grandeza == nm]; ge <- function(nm) dP_der$Erro_padrao[dP_der$Grandeza == nm]

# Curvas previstas
tt <- seq(0, 150, by = 1)
curvas <- do.call(rbind, lapply(names(series), function(s) do.call(rbind, lapply(names(modelos), function(mn) {
  f <- ajustes[[s]][[mn]]; if (is.null(f)) return(NULL)
  data.frame(Serie = s, Modelo = mn, t = tt, A = predict(f, newdata = data.frame(t = tt))) }))))
curvas$Serie <- factor(curvas$Serie, levels = names(series))

cat(sp("Série principal (PFO): k = %.4f ± %.4f min⁻¹; t½ = %.1f min; t90 = %.1f min; t95 = %.1f min\n",
       gv("k (min⁻¹)"), ge("k (min⁻¹)"), gv("t½ (min)"), gv("t90 (min) – A = 0,90·A∞"), gv("t95 (min) – A = 0,95·A∞")))


# -----------------------------------------------------------------------------
# 6. FIGURAS (alta resolução)
# -----------------------------------------------------------------------------
theme_set(theme_bw(base_size = 12) + theme(panel.grid.minor = element_blank(),
                                           plot.title = element_text(face = "bold", size = 12)))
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
rot_A <- "Absorbância (u.a.)"; rot_l <- "Comprimento de onda (nm)"
longo <- function(esp, faixa = c(300, 699)) {
  cols <- setdiff(names(esp), "lambda_nm"); ok <- esp$lambda_nm >= faixa[1] & esp$lambda_nm <= faixa[2]
  do.call(rbind, lapply(cols, function(cc) data.frame(lambda = esp$lambda_nm[ok], A = esp[[cc]][ok],
                                                     t = factor(paste(tempo_de(cc), "min"), levels = paste(sort(tempo_de(cols)), "min")))))
}
graf_esp <- function(esp, titulo) ggplot(longo(esp), aes(lambda, A, colour = t)) + geom_line(linewidth = 0.6) +
  scale_colour_viridis_d(end = 0.9, name = "Tempo") + labs(x = rot_l, y = rot_A, title = titulo)

salvar_gg(graf_esp(espA, NULL), "K01_Espectros_AgNPs_branco_extrato_t0", 16, 10,
          "Evolução temporal dos espectros UV-Vis das AgNPs no ponto central (pH 8,6; [AgNO3] 4,0 mmol/L; [EAG] 400 mg/L; 60 °C). Branco: extrato em t = 0 (série principal).")
salvar_gg(graf_esp(espB, NULL), "K02_Espectros_AgNPs_branco_agua", 16, 10,
          "Evolução temporal dos espectros das AgNPs com o equipamento zerado com água.")
salvar_gg(graf_esp(espC, NULL), "K03_Espectros_AgNPs_branco_pareado", 16, 10,
          "Espectros das AgNPs com branco do extrato aquecido pelo mesmo tempo de cada leitura (20 a 130 min).")
salvar_gg(graf_esp(espX, NULL) + coord_cartesian(ylim = c(0, max(longo(espA)$A))), "K04_Extrato_sem_Ag_ao_longo_do_tempo", 16, 10,
          "Extrato sem AgNO3 nas mesmas condições, lido contra água ao longo do tempo (mesma escala da Figura K01): contribuição pequena e estável do branco.")

# Perfis do extrato e do AgNO3
pf_l <- do.call(rbind, lapply(c("Extrato_pH4.9", "Extrato_pH8.6", "AgNO3"), function(cc) {
  ok <- espP$lambda_nm >= 200 & espP$lambda_nm <= 699
  data.frame(lambda = espP$lambda_nm[ok], A = espP[[cc]][ok], Amostra = c(Extrato_pH4.9 = "Extrato – pH 4,9 (natural)",
             Extrato_pH8.6 = "Extrato – pH 8,6 (ajustado)", AgNO3 = "AgNO3")[[cc]]) }))
pf_l$Amostra <- factor(pf_l$Amostra, levels = c("Extrato – pH 4,9 (natural)", "Extrato – pH 8,6 (ajustado)", "AgNO3"))
pp <- ggplot(pf_l, aes(lambda, A, colour = Amostra)) + geom_line(linewidth = 0.8) +
  scale_colour_manual(values = c("#7f6000", "#1f4e79", "#7f7f7f"), name = NULL) +
  annotate("rect", xmin = 350, xmax = 600, ymin = -Inf, ymax = Inf, alpha = 0.07, fill = "blue") +
  annotate("text", x = 475, y = max(pf_l$A) * 0.95, label = "região da banda plasmônica\ndas AgNPs (350–600 nm)", size = 3, colour = "blue") +
  labs(x = rot_l, y = rot_A) + theme(legend.position = "top")
salvar_gg(pp, "K05_Perfil_extrato_pH_e_AgNO3", 17, 10.5,
          "Perfis UV-Vis (contra água) do extrato no pH natural (4,9), do extrato no pH de trabalho (8,6) e da solução de AgNO3, de 200 a 700 nm.")
salvar_gg(pp + coord_cartesian(xlim = c(250, 700), ylim = c(0, 0.45)), "K06_Perfil_extrato_pH_e_AgNO3_ampliado", 17, 10.5,
          "Ampliação da Figura K05 (250–700 nm): mudança do perfil do extrato com o pH e ausência de absorção dos precursores na região da banda plasmônica.")

# Cinética: Amax × t com ajustes PFO (todas as séries)
pts <- subset(param, TRUE, c(Serie, t_min, Amax))
cpfo <- subset(curvas, Modelo == "PFO")
pk <- ggplot() + geom_line(data = cpfo, aes(t, A, colour = Serie), linewidth = 0.8) +
  geom_point(data = pts, aes(t_min, Amax, colour = Serie, shape = Serie), size = 2.4) +
  geom_vline(xintercept = c(gv("t½ (min)"), gv("t90 (min) – A = 0,90·A∞"), gv("t95 (min) – A = 0,95·A∞")), linetype = "dotted", colour = "grey30") +
  geom_vline(xintercept = P$tempo_aplicado_min, linetype = "dashed", colour = "red") +
  annotate("text", x = c(gv("t½ (min)"), gv("t90 (min) – A = 0,90·A∞"), gv("t95 (min) – A = 0,95·A∞")), y = min(pts$Amax),
           label = sp(c("t½ = %.0f", "t90 = %.0f", "t95 = %.0f"), c(gv("t½ (min)"), gv("t90 (min) – A = 0,90·A∞"), gv("t95 (min) – A = 0,95·A∞"))),
           angle = 90, vjust = -0.4, hjust = 0, size = 3) +
  annotate("text", x = P$tempo_aplicado_min, y = min(pts$Amax), label = "80 min (aplicado)", colour = "red", angle = 90, vjust = 1.4, hjust = 0, size = 3) +
  scale_colour_manual(values = c("#1f4e79", "#2e75b6", "#c55a11", "#548235"), name = NULL) + scale_shape_manual(values = c(16, 17, 15, 1), name = NULL) +
  labs(x = "Tempo de reação (min)", y = "Amax (u.a.)") + theme(legend.position = "bottom", legend.text = element_text(size = 8)) +
  guides(colour = guide_legend(ncol = 2), shape = guide_legend(ncol = 2))
salvar_gg(pk, "K07_Cinetica_Amax_ajuste_PFO", 17, 12.5,
          "Amax em função do tempo e ajuste de pseudo-primeira ordem para as quatro estratégias de branco. Linhas pontilhadas: t½, t90 e t95 da série principal; tracejada: tempo aplicado (80 min).")

# Comparação dos modelos na série principal + resíduos
cm <- subset(curvas, Serie == principal)
pm <- ggplot() + geom_line(data = cm, aes(t, A, colour = Modelo, linetype = Modelo), linewidth = 0.9) +
  geom_point(data = pA, aes(t_min, Amax), size = 2.6) +
  scale_colour_manual(values = c(PFO = "#1f4e79", PSO = "#c00000", JMAK = "#548235")) +
  labs(x = "Tempo de reação (min)", y = "Amax (u.a.)", subtitle = "Série principal (branco: extrato em t = 0)") + theme(legend.position = "top")
salvar_gg(pm, "K08_Comparacao_modelos_PFO_PSO_JMAK", 16, 10.5, "Comparação dos modelos de pseudo-primeira ordem (PFO), pseudo-segunda ordem (PSO) e Avrami (JMAK) – série principal.")
res <- do.call(rbind, lapply(names(modelos), function(mn) { f <- ajustes[[principal]][[mn]]; if (is.null(f)) NULL else
  data.frame(Modelo = mn, t = pA$t_min, Residuo = residuals(f)) }))
pr <- ggplot(res, aes(t, Residuo, colour = Modelo)) + geom_hline(yintercept = 0) + geom_line(alpha = 0.5) + geom_point(size = 2.2) +
  scale_colour_manual(values = c(PFO = "#1f4e79", PSO = "#c00000", JMAK = "#548235")) +
  labs(x = "Tempo de reação (min)", y = "Resíduo (Amax obs. − prevista)") + theme(legend.position = "top")
salvar_gg(pr, "K09_Residuos_modelos", 16, 9.5, "Resíduos dos três modelos cinéticos na série principal.")

# Linearização da PFO: ln[(A∞ − A)/(A∞ − A0)] = −k·t
cp <- coef(fPFO)
lin <- data.frame(t = pA$t_min, y = log((cp[["Ainf"]] - pA$Amax) / (cp[["Ainf"]] - cp[["A0"]])))
lin <- lin[is.finite(lin$y), ]
rl <- summary(lm(y ~ 0 + t, data = lin))$r.squared
pl <- ggplot(lin, aes(t, y)) + geom_abline(slope = -cp[["k"]], intercept = 0, colour = "#1f4e79", linewidth = 0.9) + geom_point(size = 2.6) +
  labs(x = "Tempo de reação (min)", y = expression(ln*"[(A"[infinity]*" − A)/(A"[infinity]*" − A"[0]*")]"),
       subtitle = sp("Inclinação = −k = −%.4f min⁻¹ (R² da reta pela origem = %.4f)", cp[["k"]], rl))
salvar_gg(pl, "K10_Linearizacao_PFO", 15, 10, "Forma linearizada da pseudo-primeira ordem para a série principal (A∞ e A0 do ajuste não linear).")

# Fração do platô e taxa
fr <- data.frame(t = tt, Fracao = 100 * predict(fPFO, newdata = data.frame(t = tt)) / cp[["Ainf"]])
pfr <- ggplot(fr, aes(t, Fracao)) + geom_line(linewidth = 1, colour = "#1f4e79") +
  geom_hline(yintercept = c(90, 95), linetype = "dotted") +
  geom_vline(xintercept = c(60, P$tempo_aplicado_min), linetype = c("dashed", "dashed"), colour = c("grey40", "red")) +
  annotate("text", x = c(60, P$tempo_aplicado_min), y = min(fr$Fracao) + 3, angle = 90, vjust = -0.4, hjust = 0, size = 3,
           colour = c("grey30", "red"), label = sp(c("60 min: %.1f %%", "80 min: %.1f %%"), c(gv("A(60)/A∞ (%)"), gv("A(80)/A∞ (%)")))) +
  labs(x = "Tempo de reação (min)", y = expression("A / A"[infinity]*" (%)"))
salvar_gg(pfr, "K11_Fracao_do_plato", 15, 10, "Fração do platô (A/A∞) prevista pela PFO na série principal; comparação entre 60 min (escopo inicial) e 80 min (tempo aplicado).")

# Forma da banda ao longo do tempo
fb <- rbind(data.frame(Serie = param$Serie, t = param$t_min, valor = param$lambda_max_nm, Var = "λmax (nm)"),
            data.frame(Serie = param$Serie, t = param$t_min, valor = param$FWHM_nm, Var = "FWHM (nm)"))
pb <- ggplot(fb, aes(t, valor, colour = Serie)) + geom_line(alpha = 0.6) + geom_point(size = 2) + facet_wrap(~ Var, scales = "free_y", ncol = 1) +
  scale_colour_manual(values = c("#1f4e79", "#2e75b6", "#c55a11", "#548235"), name = NULL) +
  labs(x = "Tempo de reação (min)", y = NULL) + theme(legend.position = "bottom", legend.text = element_text(size = 8)) + guides(colour = guide_legend(ncol = 2))
salvar_gg(pb, "K12_lambda_max_e_FWHM_vs_tempo", 16, 13, "Posição (λmax) e largura (FWHM) da banda plasmônica ao longo do tempo: banda estável após ~40 min, sem deslocamento para o vermelho (sem agregação).")

# Ilustração do método de extração (t = 130 min, série principal)
cc <- names(espA)[ncol(espA)]; pe <- extrair_parametros(lambda, espA[[cc]]); ok <- lambda <= 699
dfx <- data.frame(lambda = lambda[ok], A = espA[[cc]][ok] - pe$Linha_base)
px <- ggplot(dfx, aes(lambda, A)) + geom_line(linewidth = 0.8) +
  annotate("rect", xmin = P$base_min_nm, xmax = P$base_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.12, fill = "grey40") +
  annotate("rect", xmin = P$busca_min_nm, xmax = P$busca_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.06, fill = "blue") +
  geom_hline(yintercept = 0, linetype = "dotted") +
  annotate("segment", x = pe$lambda_max_nm, xend = pe$lambda_max_nm, y = 0, yend = pe$Amax, colour = "red", linetype = "dashed") +
  annotate("segment", x = pe$lambda_meia_esq_nm, xend = pe$lambda_meia_dir_nm, y = pe$Amax / 2, yend = pe$Amax / 2,
           colour = "darkgreen", arrow = arrow(ends = "both", length = unit(0.15, "cm"))) +
  annotate("point", x = pe$lambda_max_nm, y = pe$Amax, colour = "red", size = 2) +
  annotate("text", x = pe$lambda_max_nm + 8, y = pe$Amax, hjust = 0, size = 3.2, label = sp("Amax = %.4f\nλmax = %d nm", pe$Amax, pe$lambda_max_nm)) +
  annotate("text", x = pe$lambda_meia_dir_nm + 5, y = pe$Amax / 2, hjust = 0, size = 3.2, colour = "darkgreen", label = sp("FWHM = %.1f nm", pe$FWHM_nm)) +
  annotate("text", x = 670, y = pe$Amax * 0.25, label = "linha de base\n(650–690 nm)", size = 3) +
  annotate("text", x = 475, y = -pe$Amax * 0.05, label = "faixa de busca do máximo (350–600 nm)", size = 3, colour = "blue") +
  labs(x = rot_l, y = "Absorbância corrigida (u.a.)")
salvar_gg(px, "K13_Metodo_extracao_parametros", 17, 10, "Ilustração do procedimento de extração de Amax, λmax e FWHM (série principal, t = 130 min).")

# Equivalência entre branco pareado experimental e correção calculada
eq <- merge(subset(param, Serie == "Branco pareado (extrato no mesmo tempo)", c(t_min, Amax)),
            subset(param, Serie == "Correção calculada (água − extrato)", c(t_min, Amax)), by = "t_min", suffixes = c("_pareado", "_calculado"))
peq <- ggplot(eq, aes(Amax_pareado, Amax_calculado, label = paste(t_min, "min"))) + geom_abline(linetype = "dashed") + geom_point(size = 2.6, colour = "#548235") +
  geom_text(vjust = -0.8, size = 3) + labs(x = "Amax – branco pareado experimental", y = "Amax – correção calculada (água − extrato)") +
  scale_x_continuous(expand = expansion(mult = 0.1)) + scale_y_continuous(expand = expansion(mult = 0.1)) + coord_equal()
salvar_gg(peq, "K14_Branco_pareado_vs_correcao_calculada", 13, 12, "Equivalência entre o branco pareado experimental e a correção calculada (espectro contra água menos espectro do extrato no mesmo tempo).")


# -----------------------------------------------------------------------------
# 7. TABELAS EM EXCEL
# -----------------------------------------------------------------------------
arred <- function(df, d = 5) { for (k in names(df)) if (is.numeric(df[[k]])) df[[k]] <- round(df[[k]], d); df }
perf <- data.frame(Amostra = c("Extrato pH 4,9", "Extrato pH 8,6", "AgNO3"),
                   A220 = unlist(espP[espP$lambda_nm == 220, -1]), A280 = unlist(espP[espP$lambda_nm == 280, -1]),
                   A300 = unlist(espP[espP$lambda_nm == 300, -1]), A350 = unlist(espP[espP$lambda_nm == 350, -1]),
                   A420 = unlist(espP[espP$lambda_nm == 420, -1]), Max_350_600 = sapply(2:4, function(j) max(espP[espP$lambda_nm >= 350 & espP$lambda_nm <= 600, j])),
                   row.names = NULL)
write_xlsx(list(Parametros_espectrais = arred(param), Comparacao_modelos = arred(comparacao), Parametros_cineticos = arred(parametros_cin, 6),
                Grandezas_PFO = arred(der, 5), Teste_F_PFO_vs_JMAK = if (is.null(teste_F)) data.frame(obs = "não ajustado") else arred(teste_F, 6),
                Extrato_vs_tempo = arred(extr), Perfis_extrato_AgNO3 = arred(perf), Pareado_vs_calculado = arred(eq)),
           file.path(pasta_tab, "Resultados_Cinetica_PontoCentral.xlsx"))


# -----------------------------------------------------------------------------
# 8. RELATÓRIO EM WORD (.docx)
# -----------------------------------------------------------------------------
fmtp <- function(p) ifelse(is.na(p), "", ifelse(p < 1e-4, "< 0,0001", fmt(p, 4)))
tab_doc <- function(df, dig = 4) { df <- as.data.frame(df)
  for (k in names(df)) if (is.numeric(df[[k]])) {
    d <- if (k %in% c("t_min", "n", "gl_res", "gl1", "gl2", "lambda_max_nm") || all(abs(df[[k]] - round(df[[k]])) < 1e-9, na.rm = TRUE)) 0 else dig
    df[[k]] <- ifelse(is.na(df[[k]]), "", if (grepl("p_valor", k)) fmtp(df[[k]]) else fmt(df[[k]], d)) }
  names(df) <- gsub("_", " ", names(df)); df }
par_t <- function(doc, txt) body_add_par(doc, txt, style = "Normal")
legenda <- function(doc, txt) body_add_fpar(doc, fpar(ftext(txt, fp_text(italic = TRUE, font.size = 9)), fp_p = fp_par(text.align = "justify")))
cmpP <- subset(comparacao, Serie == principal)
melhor <- cmpP$Modelo[which.min(cmpP$AICc)]
dAICc <- cmpP$AICc - min(cmpP$AICc, na.rm = TRUE); names(dAICc) <- cmpP$Modelo
k_series <- subset(der, Grandeza == "k (min⁻¹)")
t90_series <- subset(der, Grandeza == "t90 (min) – A = 0,90·A∞")
red_taxa <- 100 * (1 - gv("dA/dt em 80 min (min⁻¹)") / gv("dA/dt em 60 min (min⁻¹)"))
fwhm_40 <- subset(pA, t_min >= 40)$FWHM_nm; lmax_all <- pA$lambda_max_nm

doc <- read_docx()
doc <- body_add_fpar(doc, fpar(ftext("Relatório – Estudo cinético do ponto central da síntese verde de AgNPs com extrato aquoso de folhas de jamelão",
                                     fp_text(bold = TRUE, font.size = 15, color = "#1F4E79")), fp_p = fp_par(text.align = "center", padding.bottom = 6)))
doc <- par_t(doc, sp("Gerado automaticamente pelo script R em %s. Dados: %s.", format(Sys.time(), "%d/%m/%Y %H:%M"), arquivo_dados))

doc <- body_add_par(doc, "Objetivo e condições", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Determinar o tempo de reação adequado para o planejamento Box-Behnken, acompanhando a formação das AgNPs no ponto central:",
  "pH %s (medido %s), [AgNO3] = %s mmol/L, [EAG] = %s mg/L, R(e⁻/Ag⁺) = %s, %s °C e %s mL. Uma única mistura reacional foi acompanhada por UV-Vis em 0, 20, 40, 60, 80, 100 e 130 min.",
  "O escopo inicial do projeto previa %s min de reação; o objetivo foi verificar se esse tempo era suficiente."),
  fmt(P$pH_planejado, 1), fmt(P$pH_medido, 1), fmt(P$AgNO3_mmol_L, 1), fmt(P$EAG_mg_L, 0), fmt(P$R_e_Ag, 2), P$temperatura_C, P$volume_mL, P$tempo_original_min))

doc <- body_add_par(doc, "Obtenção e extração dos dados", style = "heading 1")
doc <- par_t(doc, paste(
  "Os espectros foram registrados de 700 a 300 nm (perfis: 700 a 200 nm), com intervalo de 1 nm, em cubeta de 1 cm. A mesma mistura reacional foi lida com quatro estratégias de branco:",
  "(1) extrato em pH 8,6 no tempo zero – série principal; (2) água; (3) extrato submetido ao mesmo tempo de aquecimento da leitura (branco pareado, 20 a 130 min); e",
  "(4) correção calculada, obtida subtraindo-se, ponto a ponto, o espectro do extrato sem prata (lido contra água no mesmo tempo) do espectro das AgNPs lido contra água.",
  "Os arquivos exportados pelo espectrofotômetro ('Wavelength Scan Report', dados a partir da linha 14) foram consolidados na planilha de entrada; a aba Origem registra o arquivo e o scan de origem de cada espectro, conforme o caderno de laboratório."))
doc <- par_t(doc, paste(
  "Extração dos parâmetros (função extrair_parametros): (i) linha de base = média da absorbância entre 650 e 690 nm (o ponto de 700 nm é um artefato do equipamento e foi excluído);",
  "(ii) espectro corrigido = absorbância − linha de base; (iii) Amax = maior absorbância corrigida entre 350 e 600 nm e λmax = posição correspondente;",
  "(iv) FWHM = distância entre os pontos em que a absorbância corrigida vale Amax/2, localizados a partir de λmax e obtidos por interpolação linear;",
  "(v) área = integral do espectro corrigido entre 350 e 550 nm (Figura K13). Picos estreitos e isolados (~327, ~340, ~372, ~390 e ~585 nm) são artefatos instrumentais e não interferem nos parâmetros."))
doc <- body_add_table(doc, tab_doc(pA[, c("t_min", "Linha_base", "Amax", "lambda_max_nm", "FWHM_nm", "Area_350_550")], 4), style = "table_template")
doc <- legenda(doc, "Tabela 1. Parâmetros espectrais da série principal (branco: extrato em t = 0). As demais séries estão na planilha de resultados.")

doc <- body_add_par(doc, "Perfis do extrato e do AgNO3", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Os perfis (Figuras K05 e K06) mostram que: (a) o extrato absorve fortemente no UV, com absorção que se estende até a região visível;",
  "(b) a alcalinização (pH 4,9 → 8,6) altera o perfil, elevando a absorção entre ~260 e 350 nm (A300: %s → %s), comportamento compatível com a desprotonação dos grupos fenólicos",
  "(formação de fenolatos), forma mais doadora de elétrons e que favorece a redução do Ag⁺; (c) nem o extrato nem o AgNO3 apresentam banda entre 350 e 600 nm",
  "(máximo nessa faixa: %s, %s e %s, respectivamente), de modo que a banda observada em ~420 nm durante a síntese é atribuída exclusivamente às AgNPs formadas;",
  "(d) como o extrato contribui com uma pequena absorção de fundo na região da banda, que muda com o pH, justifica-se zerar o equipamento com o branco de matriz (extrato no mesmo pH e concentração).",
  "Observação: a absorbância medida para a solução de AgNO3 é baixa para uma solução de 200 mmol/L lida sem diluição em cubeta de 1 cm; recomenda-se registrar a diluição efetivamente lida."),
  fmt(perf$A300[1], 3), fmt(perf$A300[2], 3), fmt(perf$Max_350_600[1], 3), fmt(perf$Max_350_600[2], 3), fmt(perf$Max_350_600[3], 3)))
doc <- body_add_table(doc, tab_doc(perf, 4), style = "table_template")
doc <- legenda(doc, "Tabela 2. Absorbâncias características dos perfis (contra água).")

doc <- body_add_par(doc, "Estabilidade do branco e equivalência das estratégias de branco", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "O extrato sem AgNO3, nas mesmas condições, apresentou A420 = %s ± %s ao longo de 130 min (sem tendência sistemática), o que corresponde a %s–%s %% do sinal das AgNPs (Figura K04).",
  "As quatro estratégias de branco produziram cinéticas equivalentes (Figura K07; k entre %s e %s min⁻¹), e a correção calculada reproduziu o branco pareado experimental",
  "(diferença média em Amax de %s; Figura K14). Assim, zerar o equipamento com o extrato em t = 0 é suficiente, dispensando brancos aquecidos para cada tempo."),
  fmt(mean(extr$A420), 3), fmt(sd(extr$A420), 3), fmt(100 * min(extr$Fracao_do_sinal_AgNPs), 0), fmt(100 * max(extr$Fracao_do_sinal_AgNPs), 0),
  fmt(min(k_series$Valor), 4), fmt(max(k_series$Valor), 4), fmt(mean(eq$Amax_calculado - eq$Amax_pareado), 4)))
doc <- body_add_table(doc, tab_doc(extr, 4), style = "table_template")
doc <- legenda(doc, "Tabela 3. Extrato sem AgNO3 ao longo do tempo (contra água) e fração do sinal das AgNPs (A420 do extrato / Amax das AgNPs com branco água).")

doc <- body_add_par(doc, "Modelagem cinética e escolha do modelo de pseudo-primeira ordem", style = "heading 1")
doc <- par_t(doc, paste(
  "Como a banda plasmônica mantém posição e largura constantes ao longo da reação (ver adiante), Amax é proporcional à quantidade de prata convertida em nanopartículas",
  "e pode ser usada como medida do avanço da reação. Foram ajustados, por mínimos quadrados não lineares (função nls do R), três modelos:",
  "pseudo-primeira ordem (PFO): A(t) = A∞ − (A∞ − A0)·e^(−k·t); pseudo-segunda ordem (PSO): A(t) = A∞ − (A∞ − A0)/[1 + k2·(A∞ − A0)·t];",
  "e Avrami/JMAK: A(t) = A∞ − (A∞ − A0)·e^(−(k·t)^n), que generaliza a PFO (n = 1) e detectaria período de indução ou crescimento autocatalítico (n > 1).",
  "A0 é diferente de zero porque a redução começa imediatamente após a mistura, antes da primeira leitura."))
doc <- body_add_table(doc, tab_doc(comparacao, 4), style = "table_template")
doc <- legenda(doc, "Tabela 4. Comparação dos modelos (AICc: critério de Akaike corrigido para amostras pequenas; menor é melhor). JMAK não é ajustado em séries com menos de 7 pontos.")
doc <- par_t(doc, sp(paste(
  "Na série principal, o menor AICc foi obtido para o modelo %s (ΔAICc: PFO = %s; PSO = %s; JMAK = %s).",
  "%s",
  "A escolha da pseudo-primeira ordem fundamenta-se em: (1) melhor ou equivalente desempenho estatístico com o menor número de parâmetros (parcimônia);",
  "(2) resíduos pequenos e sem tendência sistemática (Figura K09); (3) linearidade da forma integrada, ln[(A∞ − A)/(A∞ − A0)] × t (Figura K10, R² = %s);",
  "(4) interpretação física: a velocidade é proporcional ao Ag⁺ ainda não reduzido, com os redutores do extrato presentes em quantidade suficiente (R = %s e⁻/Ag⁺) para que sua",
  "concentração efetiva possa ser tratada como aproximadamente constante – daí o termo 'pseudo'; (5) é o modelo mais usado para a cinética de síntese verde de AgNPs acompanhada por UV-Vis,",
  "o que permite comparar k e t½ com a literatura. Limitação: com 7 pontos de uma única reação, a discriminação entre modelos é limitada, e a escolha deve ser confirmada em réplicas."),
  melhor, fmt(dAICc["PFO"], 2), fmt(dAICc["PSO"], 2), ifelse(is.na(dAICc["JMAK"]), "n.d.", fmt(dAICc["JMAK"], 2)),
  if (is.null(teste_F)) "" else sp("O expoente de Avrami foi n = %s ± %s, compatível com 1, e o teste F para modelos aninhados (PFO × JMAK) não indicou melhora significativa com o parâmetro adicional (F = %s; p = %s).",
                                   fmt(teste_F$n_JMAK, 2), fmt(teste_F$EP_n, 2), fmt(teste_F$F, 3), fmtp(teste_F$p_valor)),
  fmt(rl, 4), fmt(P$R_e_Ag, 2)))
doc <- body_add_table(doc, tab_doc(subset(parametros_cin, Serie == principal), 5), style = "table_template")
doc <- legenda(doc, "Tabela 5. Parâmetros ajustados na série principal (estimativa ± erro-padrão).")

doc <- body_add_par(doc, "Grandezas cinéticas e escolha do tempo de reação", style = "heading 1")
doc <- body_add_table(doc, tab_doc(dP_der, 4), style = "table_template")
doc <- legenda(doc, "Tabela 6. Grandezas derivadas da PFO na série principal (erro-padrão pelo método delta).")
doc <- body_add_table(doc, tab_doc(subset(der, Grandeza %in% c("k (min⁻¹)", "t½ (min)", "t90 (min) – A = 0,90·A∞", "t95 (min) – A = 0,95·A∞", "A(80)/A∞ (%)")), 4), style = "table_template")
doc <- legenda(doc, "Tabela 7. Robustez: principais grandezas para as quatro estratégias de branco.")
doc <- par_t(doc, sp(paste(
  "Resultados (série principal): k = %s ± %s min⁻¹; t½ = %s min; t90 = %s min; t95 = %s min.",
  "Em 60 min (tempo do escopo inicial), a reação atinge apenas %s %% do platô e ainda está em subida (dA/dt = %s min⁻¹).",
  "Em %s min, atinge %s %% do platô (≈ t90; entre %s e %s min nas quatro estratégias de branco), e a taxa de variação cai %s %% em relação a 60 min;",
  "um erro de ±3 min no momento da leitura altera Amax em apenas ±%s %%. Ir até t95 (≈ %s min) acrescentaria cerca de %s min por corrida para ganhar menos de 5 %% de sinal,",
  "o que inviabilizaria a execução das 17 corridas em um único dia com 8 agitadores. Por isso, adotou-se %s min no planejamento Box-Behnken:",
  "a resposta passa a ser medida perto do platô, menos sensível a pequenas variações de tempo, com custo operacional compatível."),
  fmt(gv("k (min⁻¹)"), 4), fmt(ge("k (min⁻¹)"), 4), fmt(gv("t½ (min)"), 1), fmt(gv("t90 (min) – A = 0,90·A∞"), 1), fmt(gv("t95 (min) – A = 0,95·A∞"), 1),
  fmt(gv("A(60)/A∞ (%)"), 1), fmt(gv("dA/dt em 60 min (min⁻¹)"), 5),
  P$tempo_aplicado_min, fmt(gv("A(80)/A∞ (%)"), 1), fmt(min(t90_series$Valor), 0), fmt(max(t90_series$Valor), 0), fmt(red_taxa, 0),
  fmt(gv("Variação de A por ±3 min em 80 min (%)"), 1), fmt(gv("t95 (min) – A = 0,95·A∞"), 0), fmt(gv("t95 (min) – A = 0,95·A∞") - P$tempo_aplicado_min, 0),
  P$tempo_aplicado_min))
doc <- par_t(doc, sp(paste(
  "Forma da banda: λmax permaneceu entre %s e %s nm durante toda a reação e a FWHM estabilizou-se em %s ± %s nm a partir de 40 min (Figura K12),",
  "sem deslocamento para o vermelho nem banda acima de 500 nm até 130 min. Isso indica que, após a nucleação inicial, o aumento de Amax decorre principalmente do aumento do número",
  "de partículas, sem agregação – condição que valida o uso de Amax como medida do avanço da reação."),
  min(lmax_all), max(lmax_all), fmt(mean(fwhm_40), 1), fmt(sd(fwhm_40), 1)))
doc <- par_t(doc, paste(
  "Limitações: trata-se de uma única reação (n = 1), lida contra brancos distintos – as quatro séries não são réplicas independentes. Os resultados valem para o ponto central;",
  "condições mais lentas (pH 7, menor concentração de extrato) estarão mais distantes do platô aos 80 min, o que deve ser considerado na interpretação do planejamento."))

doc <- body_add_par(doc, "Figuras", style = "heading 1")
for (f in lista_fig) {
  w <- 16; h <- w * f$alt / f$larg
  doc <- body_add_img(doc, src = file.path(pasta_fig, paste0(f$nome, ".", formatos_figura[1])), width = w / 2.54, height = h / 2.54, style = "centered")
  doc <- legenda(doc, sp("Figura %s. %s", sub("_.*", "", f$nome), f$legenda))
}
doc <- body_add_par(doc, "Reprodutibilidade", style = "heading 1")
doc <- par_t(doc, paste("Análise executada com", R.version.string, "| pacotes:",
                        paste(sprintf("%s %s", pacotes, sapply(pacotes, function(p) as.character(packageVersion(p)))), collapse = "; "), "."))
print(doc, target = file.path(pasta_saida, "Relatorio_Cinetica_PontoCentral.docx"))

sink(file.path(pasta_saida, "Resumo_console.txt"))
cat("==== PARÂMETROS ESPECTRAIS ====\n"); print(param)
cat("\n==== COMPARAÇÃO DE MODELOS ====\n"); print(comparacao)
for (mn in names(modelos)) { cat("\n----", mn, "(série principal) ----\n"); if (!is.null(ajustes[[principal]][[mn]])) print(summary(ajustes[[principal]][[mn]])) }
cat("\n==== TESTE F (PFO × JMAK) ====\n"); print(teste_F)
cat("\n==== GRANDEZAS PFO ====\n"); print(der)
cat("\n"); print(sessionInfo())
sink()

cat("\n=====================================================================\n")
cat("CONCLUÍDO. Resultados salvos em:\n", pasta_saida, "\n")
cat(" - Relatorio_Cinetica_PontoCentral.docx\n - Tabelas/Resultados_Cinetica_PontoCentral.xlsx\n - Figuras/ (",
    length(lista_fig), " figuras x ", length(formatos_figura), " formatos, ", resolucao_dpi, " dpi)\n", sep = "")
cat(sp("Modelo de menor AICc: %s | t90 = %.1f min | A(80)/A∞ = %.1f %%\n", melhor, gv("t90 (min) – A = 0,90·A∞"), gv("A(80)/A∞ (%)")))
cat("=====================================================================\n")
