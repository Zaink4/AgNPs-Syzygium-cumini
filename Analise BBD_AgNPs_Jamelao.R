###############################################################################
#  ANÁLISE DO PLANEJAMENTO BOX-BEHNKEN – SÍNTESE VERDE DE NANOPARTÍCULAS DE PRATA
#  (AgNPs) COM EXTRATO AQUOSO DE FOLHAS DE JAMELÃO (Syzygium cumini)
#
#  Programa de Pós-Graduação em Química – UFES
#  Responsável: Jane Schneider de Medeiros
#  Aplicação: Trabalho de Conclusão de Curso de Ana Júlia Barcellos Dias
#  Ensaios de síntese: 09/11/2026      Versão do script: 2.0 (06/12/2026)
#  [EAG] em mg de equivalentes de ácido gálico por litro de mistura reacional, calculado
#  com o teor de fenólicos totais do extrato utilizado (E1,2; Folin-Ciocalteu, 03/12/2026).
#
#  O QUE ESTE SCRIPT FAZ
#   1. Lê a planilha "Dados_BBD_AgNPs_para_R.xlsx" (espectros UV-Vis brutos,
#      matriz do planejamento e parâmetros).
#   2. Extrai de cada espectro: linha de base, absorbância máxima (Amax),
#      comprimento de onda do máximo (lambda_max), largura a meia altura (FWHM)
#      e área da banda plasmônica.
#   3. Ajusta modelos quadráticos (superfície de resposta) para Amax e FWHM,
#      com ANOVA, falta de ajuste, R², R² ajustado, R² de predição e
#      diagnóstico de resíduos.
#   4. Faz a análise canônica, a análise de cumeeira (ridge), encontra o ponto
#      ótimo dentro da região experimental e calcula a desejabilidade.
#   5. Calcula as previsões do modelo para os ensaios de confirmação de 17/11
#      (aba Confirmacao_17nov) e a razão R entre equivalentes redutores (FRAP) e Ag+.
#   6. Compara a síntese no pH natural do extrato (4,9) com o ponto central
#      (pH 8,5), para mostrar a importância do meio alcalino.
#   7. Salva todas as figuras em alta resolução (600 dpi), as tabelas em Excel
#      e um relatório completo em Word (.docx).
#
#  COMO USAR (RStudio)
#   a) Coloque este script e a planilha de dados na mesma pasta (ou em pastas
#      diferentes, desde que você informe os caminhos abaixo).
#   b) No bloco "1. CONFIGURAÇÃO", cole o caminho da pasta entre r"( e )".
#      Pode colar exatamente como aparece no Windows Explorer (com barras \).
#   c) Clique em "Source" (ou Ctrl+Shift+S). Na primeira execução os pacotes
#      que faltarem serão instalados automaticamente (precisa de internet).
#   d) Os resultados ficam na subpasta "Resultados_R_AAAA-MM-DD".
#   e) Se os acentos aparecerem trocados no RStudio: File > Reopen with Encoding
#      > UTF-8 (o arquivo foi salvo em UTF-8). Requer R >= 4.0.
###############################################################################


# =============================================================================
# 1. CONFIGURAÇÃO  >>>>>>>>>  EDITE APENAS ESTE BLOCO  <<<<<<<<<
# =============================================================================

# Caminho da PASTA onde está a planilha de dados (cole entre r"( e )"):
pasta_trabalho <- r"(C:\Users\janeq\OneDrive\DOUTORADO - AgNPs - TCC\CCD BOX BEHNKEN\ANALISE R - BBD e CONFIRMACAO - EAG REAL)"

# Nome do arquivo de dados (não precisa mudar):
arquivo_dados <- "Dados_BBD_AgNPs_para_R.xlsx"

# Formatos das figuras ("jpg", "png", "tiff") e resolução (dpi):
formatos_figura <- c("jpg", "png")
resolucao_dpi   <- 600

# =============================================================================
# FIM DA CONFIGURAÇÃO – não é necessário alterar nada abaixo desta linha
# =============================================================================


# -----------------------------------------------------------------------------
# 2. PACOTES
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

# Se a pasta não existir, oferece a escolha interativa (RStudio/Windows)
if (!dir.exists(pasta_trabalho)) {
  if (interactive() && requireNamespace("rstudioapi", quietly = TRUE) &&
      rstudioapi::isAvailable()) {
    pasta_trabalho <- rstudioapi::selectDirectory("Selecione a pasta com a planilha de dados")
  } else if (.Platform$OS.type == "windows" && interactive()) {
    pasta_trabalho <- utils::choose.dir(caption = "Selecione a pasta com a planilha de dados")
  }
}
caminho_dados <- file.path(pasta_trabalho, arquivo_dados)
if (!file.exists(caminho_dados)) {
  stop("Planilha não encontrada em: ", caminho_dados,
       "\nConfira o caminho no bloco 1 (CONFIGURAÇÃO).")
}

pasta_saida <- file.path(pasta_trabalho, paste0("Resultados_R_", format(Sys.Date(), "%Y-%m-%d")))
pasta_fig   <- file.path(pasta_saida, "Figuras")
pasta_tab   <- file.path(pasta_saida, "Tabelas")
dir.create(pasta_fig, recursive = TRUE, showWarnings = FALSE)
dir.create(pasta_tab, recursive = TRUE, showWarnings = FALSE)

set.seed(2026)  # reprodutibilidade (não há etapas aleatórias, mas por boa prática)

# Separador decimal brasileiro (vírgula) em gráficos, tabelas e textos
# (gráficos ggplot: escalas padrão redefinidas abaixo; gráficos base: OutDec local)
virg <- function(x) ifelse(is.na(x), NA, format(x, decimal.mark = ",", trim = TRUE, drop0trailing = TRUE))
scale_x_continuous <- function(..., labels = virg) ggplot2::scale_x_continuous(..., labels = labels)
scale_y_continuous <- function(..., labels = virg) ggplot2::scale_y_continuous(..., labels = labels)
sp <- function(fmt, ...) gsub("(\\d)\\.(\\d)", "\\1,\\2", sprintf(fmt, ...))


# -----------------------------------------------------------------------------
# 3. LEITURA DOS DADOS
# -----------------------------------------------------------------------------
espectros <- as.data.frame(read_excel(caminho_dados, sheet = "Espectros"))
matriz    <- as.data.frame(read_excel(caminho_dados, sheet = "Matriz"))
origem    <- as.data.frame(read_excel(caminho_dados, sheet = "Origem"))
par_tab   <- as.data.frame(read_excel(caminho_dados, sheet = "Parametros"))
P <- setNames(as.list(par_tab$Valor), par_tab$Parametro)   # parâmetros nomeados
conf17 <- if ("Confirmacao_17nov" %in% excel_sheets(caminho_dados))
  as.data.frame(read_excel(caminho_dados, sheet = "Confirmacao_17nov")) else NULL

# Razão R entre equivalentes redutores do extrato (FRAP) e Ag+ (1 e- por Fe(III) -> Fe(II) e por Ag+ -> Ag0)
k_FRAP <- P$C_FRAP_extrato_umol_L / P$C_EAG_extrato_mg_L          # µmol Fe(II) por mg EAG
matriz$R_e_Ag <- matriz$EAG_mg_L * k_FRAP / 1000 / matriz$AgNO3_mmol_L

espectros <- espectros[order(espectros$lambda_nm), ]        # 300 -> 700 nm
lambda    <- espectros$lambda_nm
amostras  <- setdiff(names(espectros), "lambda_nm")

cat("\nDados lidos:", length(amostras), "espectros,", length(lambda), "comprimentos de onda (",
    min(lambda), "a", max(lambda), "nm ).\n")


# -----------------------------------------------------------------------------
# 4. EXTRAÇÃO DOS PARÂMETROS ESPECTRAIS
# -----------------------------------------------------------------------------
# Procedimento (idêntico ao da planilha BBD_AgNPs_Jamelao_09nov2026.xlsx):
#  (i)   Linha de base = média da absorbância entre base_min_nm e base_max_nm
#        (650–690 nm), região onde a banda plasmônica já não absorve. O ponto de
#        700 nm é o primeiro lido pelo equipamento e é um artefato (≈ -0,07).
#  (ii)  Espectro corrigido = absorbância - linha de base.
#  (iii) Amax = maior absorbância corrigida entre 350 e 600 nm;
#        lambda_max = comprimento de onda onde ela ocorre (resolução 1 nm).
#  (iv)  FWHM: a partir de lambda_max, procura-se para cada lado o primeiro ponto
#        com absorbância <= Amax/2; a posição exata de A = Amax/2 é obtida por
#        interpolação linear entre esse ponto e o vizinho.
#        FWHM = lambda(1/2, direita) - lambda(1/2, esquerda).
#  (v)   Área = integral do espectro corrigido entre 350 e 550 nm (trapézios).
extrair_parametros <- function(lam, A, P) {
  base   <- mean(A[lam >= P$base_min_nm & lam <= P$base_max_nm])
  Ac     <- A - base
  janela <- which(lam >= P$busca_min_nm & lam <= P$busca_max_nm)
  imax   <- janela[which.max(Ac[janela])]
  amax   <- Ac[imax]; meia <- amax / 2
  l <- imax; while (l > 1 && Ac[l] > meia) l <- l - 1
  r <- imax; while (r < length(Ac) && Ac[r] > meia) r <- r + 1
  lam_esq <- if (Ac[l] <= meia) approx(Ac[c(l, l + 1)], lam[c(l, l + 1)], xout = meia)$y else NA
  lam_dir <- if (Ac[r] <= meia) approx(Ac[c(r, r - 1)], lam[c(r, r - 1)], xout = meia)$y else NA
  ia   <- which(lam >= P$area_min_nm & lam <= P$area_max_nm)
  area <- sum(diff(lam[ia]) * (head(Ac[ia], -1) + tail(Ac[ia], -1)) / 2)
  data.frame(Linha_base = base, Amax_bruta = max(A[janela]), Amax = amax,
             lambda_max_nm = lam[imax], lambda_meia_esq_nm = lam_esq,
             lambda_meia_dir_nm = lam_dir, FWHM_nm = lam_dir - lam_esq,
             Area_350_550 = area, A420 = A[lam == 420])
}

parametros <- do.call(rbind, lapply(amostras, function(a)
  cbind(Corrida = a, extrair_parametros(lambda, espectros[[a]], P))))
parametros$Amax_meio_reacional <- parametros$Amax * P$FD

dados <- merge(matriz, parametros, by = "Corrida", sort = FALSE)
dados <- dados[match(amostras, dados$Corrida), ]

# Variáveis codificadas (-1, 0, +1)
dados$x1 <- round((dados$pH           - P$pH_centro)  / P$pH_delta, 10)
dados$x2 <- round((dados$AgNO3_mmol_L - P$Ag_centro)  / P$Ag_delta, 10)
dados$x3 <- round((dados$EAG_mg_L     - P$EAG_centro) / P$EAG_delta, 10)

bbd     <- subset(dados, Incluir_modelo == 1)        # 17 corridas do planejamento
centrais <- subset(bbd, Tipo == "Central")
e18     <- subset(dados, Incluir_modelo == 0)        # pH natural (controle)

cat("Parâmetros extraídos. Pontos centrais: Amax =",
    sp("%.4f ± %.4f (CV = %.2f %%)", mean(centrais$Amax), sd(centrais$Amax),
            100 * sd(centrais$Amax) / mean(centrais$Amax)), "\n")


# -----------------------------------------------------------------------------
# 5. FUNÇÕES DE MODELAGEM (superfície de resposta de 2ª ordem)
# -----------------------------------------------------------------------------
# Modelo completo (variáveis codificadas):
#  y = b0 + b1x1 + b2x2 + b3x3 + b12x1x2 + b13x1x3 + b23x2x3 + b11x1² + b22x2² + b33x3²
termos_completos <- c("x1", "x2", "x3", "x1x2", "x1x3", "x2x3", "x1q", "x2q", "x3q")
rotulos <- c(x1 = "x1 (pH)", x2 = "x2 (AgNO3)", x3 = "x3 (EAG)", x1x2 = "x1·x2",
             x1x3 = "x1·x3", x2x3 = "x2·x3", x1q = "x1²", x2q = "x2²", x3q = "x3²")

matriz_termos <- function(df) {
  data.frame(x1 = df$x1, x2 = df$x2, x3 = df$x3,
             x1x2 = df$x1 * df$x2, x1x3 = df$x1 * df$x3, x2x3 = df$x2 * df$x3,
             x1q = df$x1^2, x2q = df$x2^2, x3q = df$x3^2)
}

ajustar <- function(y, termos, df = bbd) {
  X <- matriz_termos(df); X$y <- df[[y]]
  fit <- lm(as.formula(paste("y ~", paste(termos, collapse = " + "))), data = X)
  n <- nrow(X); p <- length(termos) + 1
  yc <- df[[y]][df$Tipo == "Central"]
  SQ_res <- sum(residuals(fit)^2); gl_res <- n - p
  SQ_ep  <- sum((yc - mean(yc))^2); gl_ep <- length(yc) - 1
  SQ_fa  <- SQ_res - SQ_ep;          gl_fa <- gl_res - gl_ep
  SQ_tot <- sum((X$y - mean(X$y))^2)
  SQ_reg <- SQ_tot - SQ_res;         gl_reg <- p - 1
  QM <- c(SQ_reg / gl_reg, SQ_res / gl_res, SQ_fa / gl_fa, SQ_ep / gl_ep)
  F_reg <- QM[1] / QM[2]; F_fa <- QM[3] / QM[4]
  h <- hatvalues(fit); PRESS <- sum((residuals(fit) / (1 - h))^2)
  anova_tab <- data.frame(
    Fonte = c("Regressão", "Resíduo", "  Falta de ajuste", "  Erro puro", "Total"),
    SQ = c(SQ_reg, SQ_res, SQ_fa, SQ_ep, SQ_tot),
    gl = c(gl_reg, gl_res, gl_fa, gl_ep, n - 1),
    QM = c(QM, NA),
    F  = c(F_reg, NA, F_fa, NA, NA),
    p_valor = c(pf(F_reg, gl_reg, gl_res, lower.tail = FALSE), NA,
                pf(F_fa, gl_fa, gl_ep, lower.tail = FALSE), NA, NA))
  cf <- summary(fit)$coefficients
  coef_tab <- data.frame(Termo = c("b0 (intercepto)", rotulos[termos]),
                         Coeficiente = cf[, 1], Erro_padrao = cf[, 2],
                         t = cf[, 3], p_valor = cf[, 4],
                         Significativo = ifelse(cf[, 4] < P$alfa, "Sim", "Não"),
                         row.names = NULL)
  metr <- data.frame(
    Metrica = c("R²", "R² ajustado", "R² de predição", "PRESS", "Desvio-padrão (√QMres)",
                "CV (%)", "F calculado / F tabelado (95 %)", "p (falta de ajuste)"),
    Valor = c(1 - SQ_res / SQ_tot, 1 - (SQ_res / gl_res) / (SQ_tot / (n - 1)),
              1 - PRESS / SQ_tot, PRESS, sqrt(QM[2]), 100 * sqrt(QM[2]) / mean(X$y),
              F_reg / qf(1 - P$alfa, gl_reg, gl_res), anova_tab$p_valor[3]))
  list(fit = fit, termos = termos, y = y, anova = anova_tab, coef = coef_tab, metricas = metr)
}

# Eliminação regressiva hierárquica: remove, um por vez, o termo de maior p-valor
# (> alfa), sem remover um termo linear que ainda participe de interação/quadrático.
reduzir <- function(y) {
  termos <- termos_completos
  repeat {
    m  <- ajustar(y, termos)
    pv <- summary(m$fit)$coefficients[-1, 4]; names(pv) <- termos
    candidatos <- pv[pv > P$alfa]
    lineares_protegidos <- unique(unlist(lapply(setdiff(termos, c("x1", "x2", "x3")),
                                                function(t) regmatches(t, gregexpr("x[123]", t))[[1]])))
    candidatos <- candidatos[!(names(candidatos) %in% lineares_protegidos)]
    if (length(candidatos) == 0) return(m)
    termos <- setdiff(termos, names(which.max(candidatos)))
  }
}

prever <- function(m, x1, x2, x3, intervalo = "none", nivel = 0.95) {
  nd <- matriz_termos(data.frame(x1 = x1, x2 = x2, x3 = x3))
  predict(m$fit, newdata = nd, interval = intervalo, level = nivel)
}

# Equação em unidades reais (reparametrização exata do mesmo modelo hierárquico)
equacao_real <- function(m, digitos = 6) {
  R <- data.frame(pH = bbd$pH, Ag = bbd$AgNO3_mmol_L, EAG = bbd$EAG_mg_L, y = bbd[[m$y]])
  mapa <- c(x1 = "pH", x2 = "Ag", x3 = "EAG", x1x2 = "pH:Ag", x1x3 = "pH:EAG",
            x2x3 = "Ag:EAG", x1q = "I(pH^2)", x2q = "I(Ag^2)", x3q = "I(EAG^2)")
  fr <- lm(as.formula(paste("y ~", paste(mapa[m$termos], collapse = " + "))), data = R)
  cf <- coef(fr)
  nomes <- c("", gsub(":", "·", gsub("I\\((.*)\\^2\\)", "\\1²", names(cf)[-1])))
  nomes <- gsub("Ag", "[AgNO3]", gsub("EAG", "[EAG]", nomes))
  txt <- sp("%+.*g%s", digitos, cf, ifelse(nomes == "", "", paste0("·", nomes)))
  paste(m$y, "=", sub("^\\+", "", paste(txt, collapse = " ")))
}

equacao_codificada <- function(m, digitos = 4) {
  cf <- coef(m$fit)
  nomes <- c("", c(x1 = "x1", x2 = "x2", x3 = "x3", x1x2 = "x1x2", x1x3 = "x1x3",
                   x2x3 = "x2x3", x1q = "x1²", x2q = "x2²", x3q = "x3²")[m$termos])
  txt <- sp("%+.*f%s", digitos, cf, nomes)
  paste(m$y, "=", sub("^\\+", "", paste(txt, collapse = " ")))
}


# -----------------------------------------------------------------------------
# 6. AJUSTE DOS MODELOS
# -----------------------------------------------------------------------------
mA_completo <- ajustar("Amax", termos_completos)
mA          <- reduzir("Amax")                 # modelo final de Amax
mF_completo <- ajustar("FWHM_nm", termos_completos)
mF          <- reduzir("FWHM_nm")              # modelo final de FWHM

cat("\nModelo final Amax: ", length(mA$termos), "termos | R² =",
    sp("%.4f", mA$metricas$Valor[1]), "| R²pred =", sp("%.4f", mA$metricas$Valor[3]), "\n")
cat("Modelo final FWHM: ", length(mF$termos), "termos | R² =",
    sp("%.4f", mF$metricas$Valor[1]), "| R²pred =", sp("%.4f", mF$metricas$Valor[3]), "\n")


# -----------------------------------------------------------------------------
# 7. ANÁLISE CANÔNICA, CUMEEIRA (RIDGE) E PONTO ÓTIMO
# -----------------------------------------------------------------------------
coef_vetor <- function(m) { cf <- coef(m$fit); g <- function(k) if (k %in% names(cf)) cf[[k]] else 0
  list(b0 = cf[[1]], b = c(g("x1"), g("x2"), g("x3")),
       B = matrix(c(g("x1q"), g("x1x2") / 2, g("x1x3") / 2,
                    g("x1x2") / 2, g("x2q"), g("x2x3") / 2,
                    g("x1x3") / 2, g("x2x3") / 2, g("x3q")), 3, byrow = TRUE)) }
cv_A <- coef_vetor(mA)
x_estacionario <- -0.5 * solve(cv_A$B, cv_A$b)
autoval <- eigen(cv_A$B, symmetric = TRUE)$values
tipo_ponto <- if (all(autoval < 0)) "máximo" else if (all(autoval > 0)) "mínimo" else "ponto de sela"
y_estacionario <- as.numeric(prever(mA, x_estacionario[1], x_estacionario[2], x_estacionario[3]))

# Conversão codificado -> real
para_real <- function(x) c(pH = P$pH_centro + P$pH_delta * x[1],
                           AgNO3 = P$Ag_centro + P$Ag_delta * x[2],
                           EAG = P$EAG_centro + P$EAG_delta * x[3])

# Região experimental do BBD: |xi| <= 1 e x1²+x2²+x3² <= 2 (esfera que contém os pontos)
raio_max <- sqrt(2)

# Busca do máximo: varredura em grade (passo 0,02) + refinamento local (optim)
maximizar <- function(fun) {
  g <- seq(-1, 1, by = 0.02)
  G <- expand.grid(x1 = g, x2 = g, x3 = g)
  G <- G[rowSums(G^2) <= raio_max^2 + 1e-9, ]
  v <- fun(G$x1, G$x2, G$x3)
  x0 <- as.numeric(G[which.max(v), ])
  obj <- function(x) -fun(x[1], x[2], x[3]) + 1e3 * max(0, sum(x^2) - raio_max^2)^2
  o <- optim(x0, obj, method = "L-BFGS-B", lower = -1, upper = 1)
  x <- if (sum(o$par^2) <= raio_max^2 + 1e-4) o$par else x0
  list(x = x, valor = fun(x[1], x[2], x[3]))
}
fA <- function(a, b, c) as.numeric(prever(mA, a, b, c))
fF <- function(a, b, c) as.numeric(prever(mF, a, b, c))
otimo_A <- maximizar(fA)

# Desejabilidade de Derringer: maximizar Amax e minimizar FWHM (pesos iguais)
desej <- function(a, b, c) {
  d1 <- pmin(pmax((fA(a, b, c) - min(bbd$Amax)) / diff(range(bbd$Amax)), 0), 1)
  d2 <- pmin(pmax((max(bbd$FWHM_nm) - fF(a, b, c)) / diff(range(bbd$FWHM_nm)), 0), 1)
  sqrt(d1 * d2)
}
otimo_D <- maximizar(desej)

# Análise de cumeeira (ridge, método dos multiplicadores de Lagrange):
# para cada raio R, o máximo sobre a esfera é x(mu) = -0,5 (B - mu I)^-1 b, com mu > maior autovalor.
x_ridge <- function(mu) -0.5 * solve(cv_A$B - mu * diag(3), cv_A$b)
raios <- c(0, seq(0.1, raio_max, length.out = 14))
ridge <- do.call(rbind, lapply(raios, function(R) {
  if (R == 0) x <- c(0, 0, 0) else {
    mu <- uniroot(function(m) sqrt(sum(x_ridge(m)^2)) - R,
                  lower = max(autoval) + 1e-8, upper = max(autoval) + 1e4, tol = 1e-12)$root
    x <- x_ridge(mu) }
  r <- para_real(x)
  data.frame(Raio = R, x1 = x[1], x2 = x[2], x3 = x[3], pH = r[1], AgNO3_mmol_L = r[2],
             EAG_mg_L = r[3], Amax_prevista = fA(x[1], x[2], x[3]), row.names = NULL)
}))

# Refinamento exato: se o máximo estiver na fronteira esférica, a cumeeira no raio sqrt(2)
# fornece a solução analítica (Lagrange); usa-se a melhor das duas soluções viáveis.
x_r <- as.numeric(ridge[nrow(ridge), c("x1", "x2", "x3")])
if (all(abs(x_r) <= 1) && fA(x_r[1], x_r[2], x_r[3]) > otimo_A$valor)
  otimo_A <- list(x = x_r, valor = fA(x_r[1], x_r[2], x_r[3]))

# Intervalos no ótimo (média: IC; nova observação: IP)
ic_otimo <- prever(mA, otimo_A$x[1], otimo_A$x[2], otimo_A$x[3], "confidence")
ip_otimo <- prever(mA, otimo_A$x[1], otimo_A$x[2], otimo_A$x[3], "prediction")
ic_F     <- prever(mF, otimo_A$x[1], otimo_A$x[2], otimo_A$x[3], "confidence")

# Previsões para os ensaios de confirmação (condições arredondadas para o laboratório):
# intervalo de predição para a MÉDIA de n = 3 réplicas: ŷ ± t·sqrt(EP(ŷ)² + s²/3)
prev_conf <- function(pH, Ag, EAG, n = 3) {
  x <- c((pH - P$pH_centro) / P$pH_delta, (Ag - P$Ag_centro) / P$Ag_delta, (EAG - P$EAG_centro) / P$EAG_delta)
  pr <- predict(mA$fit, newdata = matriz_termos(data.frame(x1 = x[1], x2 = x[2], x3 = x[3])), se.fit = TRUE)
  s <- summary(mA$fit)$sigma; tq <- qt(0.975, mA$fit$df.residual)
  h <- tq * sqrt(pr$se.fit^2 + s^2 / n)
  data.frame(pH = pH, AgNO3_mmol_L = Ag, EAG_mg_L = EAG, Amax_prevista = pr$fit,
             IP95_media3_inf = pr$fit - h, IP95_media3_sup = pr$fit + h,
             FWHM_prevista_nm = fF(x[1], x[2], x[3]), row.names = NULL)
}
# Previsões para os ensaios de confirmação e ascensão de 17/11 (aba Confirmacao_17nov).
# Esta tabela é a aba Referencia_BBD da planilha da confirmação.
tab_confirmacao <- NULL
if (!is.null(conf17)) {
  tab_confirmacao <- do.call(rbind, lapply(seq_len(nrow(conf17)), function(i) {
    cc <- conf17[i, ]
    x <- c((cc$pH - P$pH_centro) / P$pH_delta, (cc$AgNO3_mmol_L - P$Ag_centro) / P$Ag_delta, (cc$EAG_mg_L - P$EAG_centro) / P$EAG_delta)
    pr <- predict(mA$fit, newdata = matriz_termos(data.frame(x1 = x[1], x2 = x[2], x3 = x[3])), se.fit = TRUE)
    s <- summary(mA$fit)$sigma; tq <- qt(0.975, mA$fit$df.residual); h <- tq * sqrt(pr$se.fit^2 + s^2 / cc$n_replicas)
    data.frame(Ponto = cc$Ponto, pH = cc$pH, AgNO3_mmol_L = cc$AgNO3_mmol_L, EAG_mg_L = cc$EAG_mg_L,
               Amax_prevista = as.numeric(pr$fit), EP_media_prevista = as.numeric(pr$se.fit),
               FWHM_prevista_nm = fF(x[1], x[2], x[3]),
               Extrapolacao = ifelse(any(abs(x) > 1 + 1e-9) || sum(x^2) > raio_max^2 + 1e-9, "Sim", "Não"),
               x1 = x[1], x2 = x[2], x3 = x[3], n_replicas = cc$n_replicas,
               IP95_media_inf = as.numeric(pr$fit) - h, IP95_media_sup = as.numeric(pr$fit) + h, row.names = NULL)
  }))
}


# -----------------------------------------------------------------------------
# 8. FIGURAS (alta resolução)
# -----------------------------------------------------------------------------
tema <- theme_bw(base_size = 12, base_family = "sans") +
  theme(panel.grid.minor = element_blank(), legend.key.height = unit(0.4, "cm"),
        plot.title = element_text(face = "bold", size = 12))
theme_set(tema)
lista_fig <- list()   # registro das figuras para o relatório

salvar_gg <- function(p, nome, larg = 17, alt = 11, legenda = "") {
  for (f in formatos_figura) {
    arq <- file.path(pasta_fig, paste0(nome, ".", f))
    if (f %in% c("jpg", "jpeg")) ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "jpeg", quality = 100)
    if (f == "png")  ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "png")
    if (f == "tiff") ggsave(arq, p, width = larg, height = alt, units = "cm", dpi = resolucao_dpi, device = "tiff", compression = "lzw")
  }
  lista_fig[[length(lista_fig) + 1]] <<- list(nome = nome, larg = larg, alt = alt, legenda = legenda)
}
salvar_base <- function(nome, larg, alt, desenho, legenda = "") {
  for (f in formatos_figura) {
    arq <- file.path(pasta_fig, paste0(nome, ".", f))
    if (f %in% c("jpg", "jpeg")) jpeg(arq, width = larg, height = alt, units = "cm", res = resolucao_dpi, quality = 100)
    if (f == "png")  png(arq, width = larg, height = alt, units = "cm", res = resolucao_dpi)
    if (f == "tiff") tiff(arq, width = larg, height = alt, units = "cm", res = resolucao_dpi, compression = "lzw")
    op <- options(OutDec = ","); desenho(); options(op); dev.off()
  }
  lista_fig[[length(lista_fig) + 1]] <<- list(nome = nome, larg = larg, alt = alt, legenda = legenda)
}

rot_pH  <- "pH"
rot_Ag  <- expression("[AgNO"[3]*"] (mmol L"^-1*")")
rot_EAG <- expression("[EAG] (mg L"^-1*")")
rot_A   <- "Absorbância (u.a.)"
faixa   <- lambda >= 300 & lambda <= 699   # 700 nm (artefato) não é plotado

longo <- do.call(rbind, lapply(amostras, function(a)
  data.frame(Corrida = a, lambda = lambda[faixa], A = espectros[[a]][faixa])))
longo$Grupo <- ifelse(longo$Corrida %in% centrais$Corrida, "Pontos centrais (pH 8,5)",
               ifelse(longo$Corrida == e18$Corrida, "pH natural 4,9 (E18)", "Corridas do BBD"))

# F01 – todos os espectros
p <- ggplot(subset(longo, Corrida != e18$Corrida), aes(lambda, A, group = Corrida, colour = Corrida)) +
  geom_line(linewidth = 0.5) +
  geom_line(data = subset(longo, Corrida == e18$Corrida), colour = "black", linetype = "dashed", linewidth = 0.8) +
  annotate("text", x = 520, y = max(longo$A) * 0.95, label = "tracejado: pH natural 4,9 (E18)", size = 3.2) +
  labs(x = "Comprimento de onda (nm)", y = rot_A, colour = NULL) +
  guides(colour = guide_legend(ncol = 2))
salvar_gg(p, "F01_Espectros_todas_corridas", 17, 11,
          "Espectros UV-Vis das 17 corridas do planejamento Box-Behnken (branco: extrato no respectivo pH e concentração) e do ensaio no pH natural do extrato (4,9, tracejado). Leitura: 50 µL + 3,50 mL de água (FD = 71).")

# F02 – repetibilidade dos pontos centrais
p <- ggplot(subset(longo, Corrida %in% centrais$Corrida), aes(lambda, A, colour = Corrida)) +
  geom_line(linewidth = 0.6) + theme(plot.subtitle = element_text(size = 9)) +
  labs(x = "Comprimento de onda (nm)", y = rot_A, colour = NULL,
       subtitle = sp("Amax = %.3f ± %.3f (CV %.1f %%) | λmax = %.0f nm | FWHM = %.1f ± %.1f nm",
                          mean(centrais$Amax), sd(centrais$Amax), 100 * sd(centrais$Amax) / mean(centrais$Amax),
                          mean(centrais$lambda_max_nm), mean(centrais$FWHM_nm), sd(centrais$FWHM_nm)))
salvar_gg(p, "F02_Pontos_centrais_repetibilidade", 16, 10,
          sp("Repetibilidade dos cinco pontos centrais (pH 8,5; [AgNO3] 4,0 mmol/L; [EAG] %.1f mg/L).", P$EAG_centro))

# F03 – importância do pH alcalino
med_c <- data.frame(lambda = lambda[faixa], A = rowMeans(espectros[faixa, centrais$Corrida]),
                    Ensaio = "pH 8,5 (média dos pontos centrais)")
e18_l <- data.frame(lambda = lambda[faixa], A = espectros[[e18$Corrida]][faixa], Ensaio = "pH 4,9 (natural do extrato)")
cmp <- rbind(med_c, e18_l)
cmp$Ensaio <- factor(cmp$Ensaio, levels = c("pH 8,5 (média dos pontos centrais)", "pH 4,9 (natural do extrato)"))
p <- ggplot(cmp, aes(lambda, A, colour = Ensaio, linetype = Ensaio)) + geom_line(linewidth = 0.9) +
  scale_colour_manual(values = c("#1f4e79", "#c00000")) +
  scale_linetype_manual(values = c("solid", "dashed")) +
  annotate("text", x = 690, y = max(cmp$A) * c(0.95, 0.85), hjust = 1, size = 3.2, colour = c("#1f4e79", "#c00000"),
           label = c(sp("pH 8,5: Amax %.3f | λmax %.0f nm | FWHM %.0f nm", mean(centrais$Amax), mean(centrais$lambda_max_nm), mean(centrais$FWHM_nm)),
                     sp("pH 4,9: Amax %.3f | λmax %.0f nm | FWHM %.0f nm", e18$Amax, e18$lambda_max_nm, e18$FWHM_nm))) +
  coord_cartesian(xlim = c(300, 700)) +
  labs(x = "Comprimento de onda (nm)", y = rot_A, colour = NULL, linetype = NULL) +
  theme(legend.position = "top")
salvar_gg(p, "F03_Efeito_pH_alcalino_vs_natural", 17, 10,
          "Efeito do pH na síntese: ponto central (pH 8,5) versus pH natural do extrato (4,9), mesmas concentrações, 60 °C, 80 min.")

# F04 – ilustração do método de extração (corrida BB13)
ex <- centrais$Corrida[1]; Aex <- espectros[[ex]]; pex <- parametros[parametros$Corrida == ex, ]
dfx <- data.frame(lambda = lambda[faixa], A = Aex[faixa] - pex$Linha_base)
p <- ggplot(dfx, aes(lambda, A)) + geom_line(linewidth = 0.8) +
  annotate("rect", xmin = P$base_min_nm, xmax = P$base_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.12, fill = "grey40") +
  annotate("rect", xmin = P$busca_min_nm, xmax = P$busca_max_nm, ymin = -Inf, ymax = Inf, alpha = 0.06, fill = "blue") +
  geom_hline(yintercept = 0, linetype = "dotted") +
  geom_segment(aes(x = pex$lambda_max_nm, xend = pex$lambda_max_nm, y = 0, yend = pex$Amax), colour = "red", linetype = "dashed") +
  geom_segment(aes(x = pex$lambda_meia_esq_nm, xend = pex$lambda_meia_dir_nm, y = pex$Amax / 2, yend = pex$Amax / 2),
               colour = "darkgreen", arrow = arrow(ends = "both", length = unit(0.15, "cm"))) +
  annotate("point", x = pex$lambda_max_nm, y = pex$Amax, colour = "red", size = 2) +
  annotate("text", x = pex$lambda_max_nm + 8, y = pex$Amax, hjust = 0, size = 3.2,
           label = sp("Amax = %.4f\nλmax = %d nm", pex$Amax, pex$lambda_max_nm)) +
  annotate("text", x = pex$lambda_meia_dir_nm + 5, y = pex$Amax / 2, hjust = 0, size = 3.2, colour = "darkgreen",
           label = sp("FWHM = %.1f nm", pex$FWHM_nm)) +
  annotate("text", x = 670, y = pex$Amax * 0.25, label = "linha de base\n(650–690 nm)", size = 3) +
  annotate("text", x = 475, y = -pex$Amax * 0.05, label = "faixa de busca do máximo (350–600 nm)", size = 3, colour = "blue") +
  labs(x = "Comprimento de onda (nm)", y = "Absorbância corrigida (u.a.)")
salvar_gg(p, "F04_Metodo_extracao_parametros", 17, 10,
          sp("Ilustração do procedimento de extração dos parâmetros espectrais (corrida %s): linha de base, Amax, λmax e FWHM.", ex))

# F05/F06 – Pareto dos efeitos padronizados
pareto <- function(m, titulo) {
  cf <- summary(m$fit)$coefficients[-1, , drop = FALSE]
  d <- data.frame(Termo = rotulos[m$termos], t = cf[, 3])
  d$Termo <- factor(d$Termo, levels = d$Termo[order(abs(d$t))])
  tc <- qt(1 - P$alfa / 2, m$fit$df.residual)
  ggplot(d, aes(abs(t), Termo, fill = t > 0)) + geom_col(width = 0.7) +
    geom_vline(xintercept = tc, linetype = "dashed", colour = "red") +
    annotate("text", x = tc, y = 0.6, label = sp(" t crítico = %.2f", tc), hjust = 0, size = 3.2, colour = "red") +
    scale_fill_manual(values = c(`TRUE` = "#2e75b6", `FALSE` = "#c55a11"), labels = c(`TRUE` = "positivo", `FALSE` = "negativo"), name = "Efeito") +
    labs(x = "|t| (efeito padronizado)", y = NULL, title = titulo)
}
salvar_gg(pareto(mA, "Amax"), "F05_Pareto_Amax", 15, 9, "Gráfico de Pareto dos efeitos padronizados para Amax (α = 0,05).")
salvar_gg(pareto(mF, "FWHM (modelo reduzido)"), "F06_Pareto_FWHM", 15, 8, "Gráfico de Pareto dos efeitos padronizados para FWHM, modelo reduzido (α = 0,05).")

# F07/F08 – diagnóstico dos resíduos (base R, 4 painéis)
diagnostico <- function(m, nome_y) function() {
  par(mfrow = c(2, 2), mar = c(4.2, 4.2, 2.2, 1), cex = 0.85)
  obs <- bbd[[m$y]]; prev <- fitted(m$fit); rs <- rstandard(m$fit)
  cor <- ifelse(bbd$Tipo == "Central", "red", "#1f4e79")
  plot(obs, prev, pch = 19, col = cor, xlab = "Observado", ylab = "Previsto", main = paste(nome_y, "– observado × previsto")); abline(0, 1, lty = 2)
  legend("topleft", c("BBD", "Centrais"), pch = 19, col = c("#1f4e79", "red"), bty = "n", cex = 0.8)
  qqnorm(rs, pch = 19, col = "#1f4e79", main = "Gráfico normal dos resíduos", xlab = "Quantis teóricos", ylab = "Resíduos padronizados"); qqline(rs, lty = 2)
  plot(prev, rs, pch = 19, col = cor, xlab = "Previsto", ylab = "Resíduo padronizado", main = "Resíduos × previsto", ylim = range(c(-3.2, 3.2, rs)))
  abline(h = 0); abline(h = c(-3, 3), lty = 3, col = "red")
  plot(seq_along(rs), rs, type = "b", pch = 19, col = cor, xlab = "Ordem da corrida (BB01–BB17)", ylab = "Resíduo padronizado", main = "Resíduos × ordem", ylim = range(c(-3.2, 3.2, rs)))
  abline(h = 0); abline(h = c(-3, 3), lty = 3, col = "red")
}
salvar_base("F07_Diagnostico_residuos_Amax", 17, 15, diagnostico(mA, "Amax"), "Diagnóstico do modelo de Amax: observado × previsto, normalidade, homocedasticidade e independência dos resíduos.")
salvar_base("F08_Diagnostico_residuos_FWHM", 17, 15, diagnostico(mF, "FWHM"), "Diagnóstico do modelo reduzido de FWHM.")

# F09–F11 (Amax) e F13–F15 (FWHM) – curvas de nível; terceiro fator fixo no ótimo de Amax
pares <- list(c(1, 2, 3), c(1, 3, 2), c(2, 3, 1))
nomes_x <- list(rot_pH, rot_Ag, rot_EAG)
real_de <- list(function(c) P$pH_centro + P$pH_delta * c, function(c) P$Ag_centro + P$Ag_delta * c,
                function(c) P$EAG_centro + P$EAG_delta * c)
nome_fixo <- c("pH", "[AgNO3] (mmol/L)", "[EAG] (mg/L)")
contorno <- function(fun, nome_resp, k, paleta = "D", inverter = FALSE) {
  a <- pares[[k]][1]; b <- pares[[k]][2]; cc <- pares[[k]][3]
  g <- seq(-1, 1, length.out = 121); G <- expand.grid(u = g, v = g)
  X <- matrix(otimo_A$x, nrow(G), 3, byrow = TRUE); X[, a] <- G$u; X[, b] <- G$v
  G$z <- fun(X[, 1], X[, 2], X[, 3]); G$U <- real_de[[a]](G$u); G$V <- real_de[[b]](G$v)
  pts <- bbd[abs(bbd[[paste0("x", cc)]]) < 1e-9, ]   # corridas com o 3º fator no nível 0
  ggplot(G, aes(U, V, z = z)) + geom_raster(aes(fill = z), interpolate = TRUE) +
    geom_contour(colour = "black", linewidth = 0.25, bins = 12) +
    scale_fill_viridis_c(option = paleta, direction = ifelse(inverter, -1, 1), name = nome_resp, labels = virg) +
    geom_point(data = pts, aes(x = real_de[[a]](pts[[paste0("x", a)]]), y = real_de[[b]](pts[[paste0("x", b)]])),
               inherit.aes = FALSE, shape = 21, fill = "white", size = 2) +
    annotate("point", x = real_de[[a]](otimo_A$x[a]), y = real_de[[b]](otimo_A$x[b]), shape = 8, colour = "red", size = 4, stroke = 1.2) +
    labs(x = nomes_x[[a]], y = nomes_x[[b]],
         subtitle = sp("%s = %.3g (ótimo); ○ corridas do BBD nesse plano; * ótimo",
                            nome_fixo[cc], real_de[[cc]](otimo_A$x[cc]))) +
    coord_cartesian(expand = FALSE) + theme(plot.subtitle = element_text(size = 8.5))
}
rot_par <- c("pH_x_AgNO3", "pH_x_EAG", "AgNO3_x_EAG")
for (k in 1:3) salvar_gg(contorno(fA, "Amax", k), sp("F%02d_Contorno_Amax_%s", 8 + k, rot_par[k]), 15, 12,
                          sp("Curvas de nível de Amax prevista (%s).", gsub("_x_", " × ", rot_par[k])))

# F12 – superfícies de resposta 3D de Amax (base R, persp)
salvar_base("F12_Superficies_3D_Amax", 27, 10, function() {
  par(mfrow = c(1, 3), mar = c(1.5, 1.5, 2, 0.5), cex = 0.75)
  g <- seq(-1, 1, length.out = 41)
  for (k in 1:3) {
    a <- pares[[k]][1]; b <- pares[[k]][2]
    Z <- outer(g, g, function(u, v) { X <- matrix(otimo_A$x, length(u), 3, byrow = TRUE); X[, a] <- u; X[, b] <- v; fA(X[, 1], X[, 2], X[, 3]) })
    nc <- 60; cores <- hcl.colors(nc, "viridis")
    zf <- (Z[-1, -1] + Z[-1, -41] + Z[-41, -1] + Z[-41, -41]) / 4
    persp(real_de[[a]](g), real_de[[b]](g), Z, theta = -40, phi = 25, expand = 0.75, ticktype = "detailed",
          col = cores[cut(zf, nc)], border = NA, shade = 0.3,
          xlab = c("pH", "AgNO3 (mM)", "EAG (mg/L)")[a], ylab = c("pH", "AgNO3 (mM)", "EAG (mg/L)")[b], zlab = "Amax",
          main = sp("%s fixo = %.3g", nome_fixo[pares[[k]][3]], real_de[[pares[[k]][3]]](otimo_A$x[pares[[k]][3]])))
  }
}, "Superfícies de resposta de Amax prevista (o terceiro fator fixo no valor ótimo).")

for (k in 1:3) salvar_gg(contorno(fF, "FWHM (nm)", k, inverter = TRUE), sp("F%02d_Contorno_FWHM_%s", 12 + k, rot_par[k]), 15, 12,
                          sp("Curvas de nível de FWHM prevista (%s); cores claras = banda mais estreita.", gsub("_x_", " × ", rot_par[k])))

# F16 – análise de cumeeira
rl <- rbind(data.frame(Raio = ridge$Raio, valor = ridge$x1, Var = "x1 (pH)"),
            data.frame(Raio = ridge$Raio, valor = ridge$x2, Var = "x2 (AgNO3)"),
            data.frame(Raio = ridge$Raio, valor = ridge$x3, Var = "x3 (EAG)"))
esc <- diff(range(ridge$Amax_prevista)) / 2
p <- ggplot() +
  geom_line(data = ridge, aes(Raio, Amax_prevista), linewidth = 1) + geom_point(data = ridge, aes(Raio, Amax_prevista), size = 1.8) +
  geom_line(data = rl, aes(Raio, min(ridge$Amax_prevista) + (valor + 1) * esc, colour = Var), linetype = "dashed") +
  scale_y_continuous(name = "Amax máxima prevista", sec.axis = sec_axis(~ (. - min(ridge$Amax_prevista)) / esc - 1, name = "Coordenada codificada", labels = virg)) +
  geom_vline(xintercept = raio_max, linetype = "dotted") +
  annotate("text", x = raio_max, y = min(ridge$Amax_prevista), label = "limite do\nplanejamento", hjust = 1.05, vjust = 0, size = 3) +
  labs(x = "Distância ao ponto central (unidades codificadas)", colour = NULL) + theme(legend.position = "top")
salvar_gg(p, "F16_Analise_cumeeira_ridge", 16, 11,
          "Análise de cumeeira: Amax máxima prevista a cada distância do ponto central (linha cheia) e coordenadas do máximo (tracejado).")

# F17 – efeitos de cada fator (perturbação) a partir do ótimo
gx <- seq(-1, 1, length.out = 101)
pert <- do.call(rbind, lapply(1:3, function(k) { X <- matrix(otimo_A$x, 101, 3, byrow = TRUE); X[, k] <- gx
  data.frame(x = gx, Amax = fA(X[, 1], X[, 2], X[, 3]), Fator = c("pH", "[AgNO3]", "[EAG]")[k]) }))
p <- ggplot(pert, aes(x, Amax, colour = Fator)) + geom_line(linewidth = 1) +
  labs(x = "Desvio em relação ao ótimo (unidades codificadas: -1 a +1)", y = "Amax prevista", colour = NULL) + theme(legend.position = "top")
salvar_gg(p, "F17_Perturbacao_Amax", 14, 10, "Gráfico de perturbação: variação de Amax prevista com cada fator, mantendo os demais no ótimo.")

# F18 – observado × previsto com barras de parâmetros por corrida
pc <- data.frame(Corrida = bbd$Corrida, Observado = bbd$Amax, Previsto = fitted(mA$fit))
p <- ggplot(rbind(data.frame(Corrida = pc$Corrida, Amax = pc$Observado, Tipo = "Observado"),
                  data.frame(Corrida = pc$Corrida, Amax = pc$Previsto, Tipo = "Previsto (modelo)")),
            aes(Corrida, Amax, fill = Tipo)) + geom_col(position = position_dodge(0.8), width = 0.75) +
  scale_fill_manual(values = c("#1f4e79", "#9dc3e6")) + labs(x = NULL, y = "Amax", fill = NULL) +
  theme(axis.text.x = element_text(angle = 90, vjust = 0.5), legend.position = "top")
salvar_gg(p, "F18_Amax_observado_previsto_por_corrida", 17, 9, "Amax observada e prevista pelo modelo para cada corrida do planejamento.")


# -----------------------------------------------------------------------------
# 9. TABELAS EM EXCEL
# -----------------------------------------------------------------------------
arred <- function(df, d = 5) { for (k in names(df)) if (is.numeric(df[[k]])) df[[k]] <- round(df[[k]], d); df }
tab_param <- arred(dados[, c("Corrida", "Tipo", "pH", "AgNO3_mmol_L", "EAG_mg_L", "R_e_Ag", "x1", "x2", "x3", "Linha_base", "Amax_bruta",
                             "Amax", "Amax_meio_reacional", "lambda_max_nm", "lambda_meia_esq_nm", "lambda_meia_dir_nm", "FWHM_nm", "Area_350_550", "A420")])
tab_otimo <- arred(data.frame(
  Criterio = c("Máximo de Amax (região do BBD)", "Desejabilidade (máx. Amax, mín. FWHM)", "Ponto estacionário (análise canônica)"),
  x1 = c(otimo_A$x[1], otimo_D$x[1], x_estacionario[1]), x2 = c(otimo_A$x[2], otimo_D$x[2], x_estacionario[2]),
  x3 = c(otimo_A$x[3], otimo_D$x[3], x_estacionario[3]),
  pH = c(para_real(otimo_A$x)[1], para_real(otimo_D$x)[1], para_real(x_estacionario)[1]),
  AgNO3_mmol_L = c(para_real(otimo_A$x)[2], para_real(otimo_D$x)[2], para_real(x_estacionario)[2]),
  EAG_mg_L = c(para_real(otimo_A$x)[3], para_real(otimo_D$x)[3], para_real(x_estacionario)[3]),
  R_e_Ag = c(para_real(otimo_A$x)[3] / para_real(otimo_A$x)[2], para_real(otimo_D$x)[3] / para_real(otimo_D$x)[2],
             para_real(x_estacionario)[3] / para_real(x_estacionario)[2]) * k_FRAP / 1000,
  Amax_prevista = c(otimo_A$valor, fA(otimo_D$x[1], otimo_D$x[2], otimo_D$x[3]), y_estacionario),
  FWHM_prevista_nm = c(fF(otimo_A$x[1], otimo_A$x[2], otimo_A$x[3]), fF(otimo_D$x[1], otimo_D$x[2], otimo_D$x[3]), NA),
  Desejabilidade = c(desej(otimo_A$x[1], otimo_A$x[2], otimo_A$x[3]), otimo_D$valor, NA)), 4)
write_xlsx(list(Parametros_espectrais = tab_param,
                Coef_Amax = arred(mA$coef), ANOVA_Amax = arred(mA$anova, 6), Metricas_Amax = arred(mA$metricas),
                Coef_FWHM_reduzido = arred(mF$coef), ANOVA_FWHM = arred(mF$anova, 6), Metricas_FWHM = arred(mF$metricas),
                Coef_FWHM_completo = arred(mF_completo$coef),
                Otimo = tab_otimo, Cumeeira = arred(ridge, 4),
                Referencia_confirmacao = if (is.null(tab_confirmacao)) data.frame() else arred(tab_confirmacao, 5)),
           file.path(pasta_tab, "Resultados_BBD_AgNPs.xlsx"))


# -----------------------------------------------------------------------------
# 10. RELATÓRIO EM WORD (.docx)
# -----------------------------------------------------------------------------
fmt  <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")
fmtp <- function(p) ifelse(is.na(p), "", ifelse(p < 1e-4, "< 0,0001", fmt(p, 4)))
tab_doc <- function(df, dig = 4) { df <- as.data.frame(df)
  for (k in names(df)) if (is.numeric(df[[k]])) {
    d <- if (k == "pH") 2 else if (k %in% c("gl", "lambda_max_nm") || all(abs(df[[k]] - round(df[[k]])) < 1e-9, na.rm = TRUE)) 0 else dig
    df[[k]] <- ifelse(is.na(df[[k]]), "", if (grepl("p_valor", k)) fmtp(df[[k]]) else fmt(df[[k]], d)) }
  names(df) <- gsub("_", " ", names(df)); df }
par_t <- function(doc, txt, estilo = "Normal") body_add_par(doc, txt, style = estilo)
legenda <- function(doc, txt) body_add_fpar(doc, fpar(ftext(txt, fp_text(italic = TRUE, font.size = 9)), fp_p = fp_par(text.align = "justify")))

mA_m <- setNames(mA$metricas$Valor, mA$metricas$Metrica); mF_m <- setNames(mF$metricas$Valor, mF$metricas$Metrica)
oA <- para_real(otimo_A$x); oD <- para_real(otimo_D$x)
sig_A <- mA$coef$Termo[-1][mA$coef$Significativo[-1] == "Sim"]
ns_A  <- mA_completo$coef$Termo[-1][mA_completo$coef$Significativo[-1] == "Não"]

doc <- read_docx()
doc <- body_add_fpar(doc, fpar(ftext("Relatório – Planejamento Box-Behnken da síntese verde de AgNPs com extrato aquoso de folhas de jamelão",
                                      fp_text(bold = TRUE, font.size = 15, color = "#1F4E79")), fp_p = fp_par(text.align = "center", padding.bottom = 6)))
doc <- par_t(doc, sp("Gerado automaticamente pelo script R em %s. Dados: %s.", format(Sys.time(), "%d/%m/%Y %H:%M"), arquivo_dados))

doc <- body_add_par(doc, "Planejamento e condições experimentais", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Planejamento Box-Behnken com três fatores em três níveis: pH (X1: 7,0; 8,5; 10,0), concentração de AgNO3 na reação (X2: 2,0; 4,0; 6,0 mmol/L)",
  "e concentração de extrato expressa em equivalentes de ácido gálico na mistura reacional (X3: %s mg EAG/L), com 12 corridas nas arestas e 5 repetições do ponto central (BB13–BB17),",
  "totalizando 17 ensaios. Condições fixas: %s °C, %s min de reação (definido em estudo cinético prévio) e volume de %s mL.",
  "Um ensaio adicional (E18) foi realizado no pH natural do extrato (4,9), com as concentrações do ponto central, como controle do efeito do meio alcalino.",
  "Variáveis codificadas: x1 = (pH − 8,5)/1,5; x2 = ([AgNO3] − 4)/2; x3 = ([EAG] − %s)/%s."),
  paste(fmt(P$EAG_centro + P$EAG_delta * c(-1, 0, 1), 1), collapse = "; "), P$temperatura_C, P$tempo_min, P$volume_mL,
  fmt(P$EAG_centro, 1), fmt(P$EAG_delta, 1)))
doc <- par_t(doc, sp(paste(
  "A concentração de extrato na mistura reacional foi calculada a partir do teor de fenólicos totais do extrato aquoso utilizado (E1,2: %s mg EAG/L,",
  "método de Folin-Ciocalteu). O poder redutor férrico do mesmo extrato (FRAP: %s µmol Fe(II)/L; %s µmol Fe(II) por mg EAG) foi usado para calcular R,",
  "a razão entre os equivalentes redutores do extrato e o Ag⁺ de cada corrida (as reduções Fe³⁺ → Fe²⁺ e Ag⁺ → Ag⁰ envolvem um elétron cada)."),
  fmt(P$C_EAG_extrato_mg_L, 1), fmt(P$C_FRAP_extrato_umol_L, 0), fmt(k_FRAP, 2)))

doc <- body_add_par(doc, "Obtenção e extração dos dados espectrais", style = "heading 1")
doc <- par_t(doc, paste(
  "Os espectros foram registrados em espectrofotômetro UV-Vis de 700 a 300 nm, com intervalo de 1 nm, em cubeta de quartzo de 1 cm.",
  "Para a leitura, 50 µL da mistura reacional foram adicionados a 3,50 mL de água destilada na cubeta (fator de diluição = 71) e homogeneizados suavemente, sem formação de bolhas;",
  "o equipamento foi zerado com o branco de matriz (extrato no mesmo pH e concentração, sem AgNO3, diluído da mesma forma).",
  "Os arquivos exportados pelo equipamento (relatório 'Wavelength Scan Report', dados a partir da linha 14) foram consolidados na planilha de entrada deste script (aba Espectros), com o registro do arquivo e do scan de origem de cada espectro (aba Origem).",
  "As absorbâncias apresentadas são as lidas na diluição; a coluna Amax_meio_reacional da tabela de resultados traz Amax × 71."))
doc <- par_t(doc, paste(
  "Extração dos parâmetros (função extrair_parametros do script): (i) linha de base = média da absorbância entre 650 e 690 nm, região sem absorção da banda plasmônica",
  "(o ponto de 700 nm, primeiro lido pelo equipamento, é um artefato e foi excluído); (ii) espectro corrigido = absorbância − linha de base;",
  "(iii) Amax = maior absorbância corrigida entre 350 e 600 nm e λmax = comprimento de onda correspondente (resolução de 1 nm);",
  "(iv) FWHM = distância entre os dois comprimentos de onda em que a absorbância corrigida vale Amax/2, localizados a partir de λmax para cada lado e obtidos por interpolação linear entre os pontos vizinhos;",
  "(v) área da banda = integral do espectro corrigido entre 350 e 550 nm (regra dos trapézios). Picos estreitos e isolados em ~327, ~340, ~372, ~390 e ~585 nm são artefatos instrumentais (troca de lâmpada/filtro) e não interferem nos parâmetros (Figura F04)."))
tab1 <- tab_doc(tab_param[, c("Corrida", "pH", "AgNO3_mmol_L", "EAG_mg_L", "R_e_Ag", "Linha_base", "Amax", "lambda_max_nm", "FWHM_nm", "Area_350_550")], 3)
tab1[[4]] <- fmt(tab_param$EAG_mg_L, 1); tab1[[5]] <- fmt(tab_param$R_e_Ag, 2)
names(tab1) <- c("Corrida", "pH", "[AgNO3] (mmol/L)", "[EAG] (mg/L)", "R (e⁻/Ag⁺)", "Linha de base", "Amax", "λmax (nm)", "FWHM (nm)", "Área 350–550")
doc <- body_add_table(doc, tab1, style = "table_template")
doc <- legenda(doc, "Tabela 1. Matriz do planejamento e parâmetros espectrais extraídos (Amax e área: absorbância lida na diluição 50 µL + 3,50 mL).")
doc <- par_t(doc, sp("Pontos centrais: Amax = %s ± %s (CV = %s %%); λmax = %s nm; FWHM = %s ± %s nm. A baixa dispersão indica boa repetibilidade do preparo e da leitura.",
  fmt(mean(centrais$Amax)), fmt(sd(centrais$Amax)), fmt(100 * sd(centrais$Amax) / mean(centrais$Amax), 2), fmt(mean(centrais$lambda_max_nm), 0),
  fmt(mean(centrais$FWHM_nm), 1), fmt(sd(centrais$FWHM_nm), 1)))

doc <- body_add_par(doc, "Modelo para Amax", style = "heading 1")
doc <- par_t(doc, paste(
  "Ajustou-se o modelo quadrático completo por mínimos quadrados ordinários (função lm do R). A significância dos coeficientes foi avaliada pelo teste t (α = 0,05)",
  "e o modelo foi reduzido por eliminação regressiva hierárquica (remoção, um a um, do termo de maior p-valor acima de 0,05, sem remover termo linear presente em interação ou termo quadrático).",
  "A soma de quadrados do resíduo foi desdobrada em falta de ajuste e erro puro (estimado pelas cinco repetições do ponto central). O R² de predição foi calculado como 1 − PRESS/SQtotal,",
  "com PRESS = Σ[eᵢ/(1 − hᵢᵢ)]², em que hᵢᵢ é a alavanca da corrida i."))
doc <- par_t(doc, if (length(ns_A) == 0) sp("No modelo completo de Amax, todos os %d termos foram significativos (p < 0,05); portanto o modelo final é o completo.", length(termos_completos))
             else sp("No modelo completo de Amax, os termos não significativos foram: %s. O modelo final contém %d termos.", paste(ns_A, collapse = ", "), length(mA$termos)))
doc <- body_add_table(doc, tab_doc(mA$coef, 5), style = "table_template")
doc <- legenda(doc, "Tabela 2. Coeficientes do modelo final de Amax (variáveis codificadas).")
doc <- body_add_table(doc, tab_doc(mA$anova, 6), style = "table_template")
doc <- legenda(doc, "Tabela 3. Análise de variância do modelo de Amax.")
doc <- body_add_table(doc, tab_doc(mA$metricas, 4), style = "table_template")
doc <- legenda(doc, "Tabela 4. Indicadores de qualidade do modelo de Amax.")
doc <- par_t(doc, "Equação em variáveis codificadas:"); doc <- par_t(doc, equacao_codificada(mA, 4))
doc <- par_t(doc, "Equação em unidades reais (pH; [AgNO3] em mmol/L; [EAG] em mg/L):"); doc <- par_t(doc, equacao_real(mA, 6))
sw_A <- shapiro.test(residuals(mA$fit))
doc <- par_t(doc, sp(paste(
  "Interpretação: o modelo é %s (F = %s; p %s) e explica %s %% da variação de Amax (R² ajustado = %s). A falta de ajuste %s (p = %s),",
  "ou seja, o modelo quadrático %s. O R² de predição (%s) %s, indicando boa capacidade preditiva. Os resíduos %s distribuição normal (Shapiro-Wilk: W = %s; p = %s)",
  "e não mostram tendência em relação aos valores previstos nem à ordem das corridas (Figura F07). Os maiores efeitos (Figura F05) são, em ordem: %s."),
  ifelse(mA$anova$p_valor[1] < P$alfa, "significativo", "não significativo"), fmt(mA$anova$F[1], 2), fmtp(mA$anova$p_valor[1]),
  fmt(100 * mA_m[["R²"]], 2), fmt(mA_m[["R² ajustado"]]),
  ifelse(mA_m[["p (falta de ajuste)"]] > P$alfa, "não é significativa", "é significativa"), fmt(mA_m[["p (falta de ajuste)"]]),
  ifelse(mA_m[["p (falta de ajuste)"]] > P$alfa, "descreve adequadamente os dados dentro do erro experimental", "não descreve completamente a curvatura dos dados"),
  fmt(mA_m[["R² de predição"]]), ifelse(abs(mA_m[["R² ajustado"]] - mA_m[["R² de predição"]]) < 0.2, "é coerente com o R² ajustado (diferença < 0,2)", "difere do R² ajustado em mais de 0,2"),
  ifelse(sw_A$p.value > P$alfa, "são compatíveis com", "desviam da"), fmt(sw_A$statistic), fmt(sw_A$p.value),
  paste(mA$coef$Termo[-1][order(-abs(mA$coef$t[-1]))], collapse = " > ")))

doc <- body_add_par(doc, "Modelo para FWHM", style = "heading 1")
sw_F <- shapiro.test(residuals(mF$fit))
doc <- par_t(doc, sp("Após a eliminação regressiva, o modelo de FWHM manteve os termos: %s.", paste(rotulos[mF$termos], collapse = ", ")))
doc <- body_add_table(doc, tab_doc(mF$coef, 4), style = "table_template"); doc <- legenda(doc, "Tabela 5. Coeficientes do modelo reduzido de FWHM (nm).")
doc <- body_add_table(doc, tab_doc(mF$anova, 4), style = "table_template"); doc <- legenda(doc, "Tabela 6. Análise de variância do modelo de FWHM.")
doc <- body_add_table(doc, tab_doc(mF$metricas, 4), style = "table_template"); doc <- legenda(doc, "Tabela 7. Indicadores de qualidade do modelo de FWHM.")
doc <- par_t(doc, equacao_codificada(mF, 3)); doc <- par_t(doc, equacao_real(mF, 6))
doc <- par_t(doc, sp(paste(
  "Interpretação: R² = %s e R² de predição = %s. A falta de ajuste %s (p = %s). %s",
  "O pH é o fator dominante (coeficiente %s): o aumento do pH estreita a banda plasmônica, sugerindo distribuição de tamanhos mais estreita, enquanto o aumento de AgNO3 a alarga."),
  fmt(mF_m[["R²"]]), fmt(mF_m[["R² de predição"]]),
  ifelse(mF_m[["p (falta de ajuste)"]] > P$alfa, "não é significativa", "é significativa"), fmt(mF_m[["p (falta de ajuste)"]]),
  ifelse(mF_m[["p (falta de ajuste)"]] > P$alfa, "",
         sp("Isso ocorre porque o erro puro é muito pequeno (DP dos pontos centrais = %s nm), de modo que pequenos desvios sistemáticos se tornam detectáveis; o modelo deve ser usado para indicar tendências, e não para previsões exatas de FWHM.", fmt(sd(centrais$FWHM_nm), 2))),
  fmt(coef(mF$fit)[["x1"]], 2)))

doc <- body_add_par(doc, "Otimização", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "Análise canônica de Amax: autovalores da matriz B = %s; o ponto estacionário é um %s, localizado em x = (%s), fora da região experimental",
  "(distância %s do centro, contra o limite de %s). Assim, não existe máximo no interior da região estudada e o ótimo foi buscado dentro do domínio do planejamento",
  "(|xi| ≤ 1 e x1² + x2² + x3² ≤ 2), por varredura em grade (passo 0,02) seguida de refinamento numérico (optim, L-BFGS-B)."),
  paste(fmt(autoval, 4), collapse = "; "), tipo_ponto, paste(fmt(x_estacionario, 2), collapse = "; "), fmt(sqrt(sum(x_estacionario^2)), 1), fmt(raio_max, 3)))
tab_otimo_t <- data.frame(Indicador = names(tab_otimo)[-1], t(tab_otimo[, -1]), row.names = NULL, check.names = FALSE)
names(tab_otimo_t)[-1] <- c("Máximo de Amax", "Desejabilidade", "Ponto estacionário")
for (k in 2:4) tab_otimo_t[[k]] <- ifelse(is.na(tab_otimo_t[[k]]), "", fmt(tab_otimo_t[[k]], 3))
doc <- body_add_table(doc, tab_otimo_t, style = "table_template")
doc <- legenda(doc, "Tabela 8. Condições ótimas e respostas previstas (x1–x3 codificadas; o ponto estacionário fica fora da região experimental e não tem significado físico).")
doc <- par_t(doc, sp(paste(
  "Ótimo para máxima Amax: pH %s; [AgNO3] %s mmol/L; [EAG] %s mg/L. Amax prevista = %s (IC 95 %% da média: %s a %s; IP 95 %% para uma nova observação: %s a %s);",
  "FWHM prevista = %s nm. A análise de cumeeira (Tabela 9, Figura F16) mostra que Amax cresce continuamente até o limite do planejamento,",
  "na direção de pH ≈ 9,4 com aumento conjunto de AgNO3 e extrato, o que indica que o máximo absoluto pode estar além da região estudada."),
  fmt(oA[1], 2), fmt(oA[2], 2), fmt(oA[3], 0), fmt(otimo_A$valor), fmt(ic_otimo[2]), fmt(ic_otimo[3]), fmt(ip_otimo[2]), fmt(ip_otimo[3]),
  fmt(fF(otimo_A$x[1], otimo_A$x[2], otimo_A$x[3]), 1)))
doc <- body_add_table(doc, tab_doc(ridge, 3), style = "table_template"); doc <- legenda(doc, "Tabela 9. Análise de cumeeira de Amax.")
doc <- par_t(doc, sp("Compromisso pela desejabilidade (maximizar Amax e minimizar FWHM, pesos iguais): pH %s; [AgNO3] %s mmol/L; [EAG] %s mg/L; D = %s.",
                          fmt(oD[1], 2), fmt(oD[2], 2), fmt(oD[3], 0), fmt(otimo_D$valor, 3)))
if (!is.null(tab_confirmacao)) {
  tc <- tab_doc(tab_confirmacao[, c("Ponto", "pH", "AgNO3_mmol_L", "EAG_mg_L", "Amax_prevista", "EP_media_prevista", "IP95_media_inf", "IP95_media_sup", "FWHM_prevista_nm", "Extrapolacao")], 4)
  tc[[4]] <- fmt(tab_confirmacao$EAG_mg_L, 1)
  doc <- body_add_table(doc, tc, style = "table_template")
  doc <- legenda(doc, sp(paste("Tabela 10. Previsões do modelo para os ensaios de confirmação e ascensão de 17/11 (extrato E3,4; [EAG] calculado com o teor de fenólicos desse extrato),",
                               "com intervalo de predição de 95 %% para a média do número de réplicas de cada ensaio. Extrapolação = fora da região do planejamento (|xi| > 1 ou Σxi² > 2).",
                               "Esta tabela corresponde à aba Referencia_BBD da planilha da confirmação.")))
}

doc <- body_add_par(doc, "Importância do meio alcalino", style = "heading 1")
doc <- par_t(doc, sp(paste(
  "No pH natural do extrato (4,9), com as mesmas concentrações do ponto central, obteve-se Amax = %s, λmax = %s nm e FWHM = %s nm,",
  "contra Amax = %s, λmax = %s nm e FWHM = %s nm em pH 8,5 (média dos pontos centrais). Em pH ácido, a Amax foi %s %% menor, a banda deslocou-se %s nm para o vermelho e alargou %s %%,",
  "o que indica menor formação de nanopartículas e partículas maiores e/ou mais polidispersas. O meio alcalino favorece a desprotonação dos grupos fenólicos do extrato,",
  "aumentando seu poder redutor e acelerando a nucleação (Figura F03)."),
  fmt(e18$Amax), fmt(e18$lambda_max_nm, 0), fmt(e18$FWHM_nm, 1), fmt(mean(centrais$Amax)), fmt(mean(centrais$lambda_max_nm), 0), fmt(mean(centrais$FWHM_nm), 1),
  fmt(100 * (1 - e18$Amax / mean(centrais$Amax)), 1), fmt(e18$lambda_max_nm - mean(centrais$lambda_max_nm), 0), fmt(100 * (e18$FWHM_nm / mean(centrais$FWHM_nm) - 1), 1)))

doc <- body_add_par(doc, "Figuras", style = "heading 1")
for (i in seq_along(lista_fig)) {
  f <- lista_fig[[i]]; arq <- file.path(pasta_fig, paste0(f$nome, ".", formatos_figura[1]))
  w <- 16; h <- w * f$alt / f$larg
  doc <- body_add_img(doc, src = arq, width = w / 2.54, height = h / 2.54, style = "centered")
  doc <- legenda(doc, sp("Figura %s. %s", sub("_.*", "", f$nome), f$legenda))
}

doc <- body_add_par(doc, "Reprodutibilidade", style = "heading 1")
doc <- par_t(doc, paste("Análise executada com", R.version.string, "| pacotes:",
                        paste(sp("%s %s", pacotes, sapply(pacotes, function(p) as.character(packageVersion(p)))), collapse = "; "), "."))
doc <- par_t(doc, "O script completo, a planilha de dados e as tabelas de resultados acompanham este relatório, permitindo a reprodução integral da análise.")
print(doc, target = file.path(pasta_saida, "Relatorio_BBD_AgNPs.docx"))

# Cópia do resumo no console e em texto
sink(file.path(pasta_saida, "Resumo_console.txt"))
cat("==== MODELO Amax ====\n"); print(summary(mA$fit)); print(mA$anova); print(mA$metricas)
cat("\n", equacao_codificada(mA), "\n", equacao_real(mA), "\n")
cat("\n==== MODELO FWHM (reduzido) ====\n"); print(summary(mF$fit)); print(mF$anova); print(mF$metricas)
cat("\n", equacao_codificada(mF, 3), "\n", equacao_real(mF), "\n")
cat("\n==== ÓTIMO ====\n"); print(tab_otimo); print(ridge)
cat("\n==== REFERÊNCIA PARA A CONFIRMAÇÃO (17/11) ====\n"); print(tab_confirmacao)
cat("\n"); print(sessionInfo())
sink()

cat("\n=====================================================================\n")
cat("CONCLUÍDO. Resultados salvos em:\n", pasta_saida, "\n")
cat(" - Relatorio_BBD_AgNPs.docx\n - Tabelas/Resultados_BBD_AgNPs.xlsx\n - Figuras/ (", length(lista_fig), "figuras x",
    length(formatos_figura), "formatos, ", resolucao_dpi, " dpi)\n", sep = "")
cat(sp("Ótimo (máx. Amax): pH %.2f | AgNO3 %.2f mmol/L | EAG %.0f mg/L | Amax prevista %.4f\n", oA[1], oA[2], oA[3], otimo_A$valor))
cat("=====================================================================\n")
