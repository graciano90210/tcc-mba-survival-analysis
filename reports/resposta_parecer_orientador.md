# Resposta ao parecer do orientador (V27 → V33)

Prof. Vicente G. Cancho, parecer recebido em 26/11/2026. Versão revisada: V33 (30/11/2026).

## E-mail

Assunto: Re: Relatório do TCC

Prezado Prof. Vicente,

Muito obrigado pela leitura cuidadosa e pelo parecer detalhado. Fiquei muito contente com a avaliação.

Segue em anexo a versão revisada (V33), em que incorporei as recomendações. Desde o adiantamento V27, também concluí os Sprints 5 e 6 (validação temporal, renda do setor censitário, modelo de Fine e Gray com IPCW, Random Survival Forest, modelo de fração de cura, variáveis macroeconômicas, valores SHAP e DeepHit). Abaixo resumo como cada ponto do parecer foi atendido e em que seção.

Fico à disposição para qualquer comentário.

Atenciosamente,
Juan Fernando Graciano Pinzón

## Como cada recomendação foi atendida

| Recomendação do parecer | Como foi atendida na V33 | Onde |
|---|---|---|
| 3.1 EPV de 10 a 15 e penalização | 15 variáveis com 150 defaults no treino temporal (EPV de 10) e 200 na base completa (EPV de 13); modelo de Fine e Gray com penalização L2 | §7.1 e §7.4 |
| 3.1 Regularização do RSF | Mínimo de 15 créditos por folha, o que limita a profundidade das árvores; hiperparâmetros fixados antes do teste | §7.1 |
| 3.1 Dropout, weight decay e early stopping no DeepHit | Rede pequena (2 x 32), dropout de 0,2, weight decay, parada antecipada com clientes separados e média de 5 sementes. AUC de 0,941 e captura de 83%, contra 0,950 e 88% do Fine e Gray | §7.1 e §7.3 |
| 3.1 Valorizar o resultado se o Fine e Gray igualar as redes | Tabela 12 com 8 modelos: todos ficam com AUC entre 0,94 e 0,95; conclusão de que o limite está na informação, e não no algoritmo; a variante LSTM foi descartada com justificativa | §7.3, Tabela 12 |
| 3.2 Censura administrativa nas safras finais | O teste usa apenas os créditos de janeiro a setembro de 2025 (os de outubro em diante não têm 120 dias até a extração); os ainda abertos entram como censurados | §7.2 |
| 3.2 Índice de Uno e AUC dependente do tempo (IPCW) | Fine e Gray: C de Uno de 0,949 e AUC dependente do tempo de 0,963, 0,954 e 0,955 aos 120, 150 e 180 dias; a ordem dos modelos se mantém | §7.2 e §7.3 |
| 3.2 Sensibilidade ao choque de 2020 | Treino de 2021 a 2024: AUC de 0,952, captura de 88% e C de Uno de 0,950, contra 0,950, 88% e 0,949; razões de risco praticamente iguais | §7.3 |
| 3.3 CIF por faixa de risco previsto | Nova Figura 8: no top 10%, 10,5% de default em um ano, contra 0,5% na faixa de 10% a 30% e quase zero nos demais 70%; a maior parte entre os dias 120 e 180 | §7.3, Figura 8 |
| 3.4 VIF entre atraso, saldo e pagamento relativo | VIF de 14,7 (saldo), 11,5 (atraso) e 3,6 (pagamento relativo); as três devem ser interpretadas em conjunto | §7.4 |
| 3.4 Clareza temporal de "dias sem cobrança no bloco" | A variável conta os domingos e feriados da semana seguinte à fotografia, conhecidos de antemão pelo calendário (sem vazamento); descrição corrigida | Tabela 6 |
| 3.4 Imputação da renda sem vazamento | A renda do setor não entrou nos modelos, porque não mostrou gradiente (efeito regional, e não de renda); não há imputação nos modelos | §6.2 |
| 4 Dimensionamento operacional por escritório | Nova Seção 7.6 e Tabela 14: cerca de 9,5 alertas por semana (3 por escritório), 37 dos 42 defaults e 20% do saldo em aberto (R$ 494 mil) no top 10% | §7.6, Tabela 14 |
| 4 Perfis SHAP contrastantes | Cliente recorrente com bom histórico que piorou na terceira semana (o histórico reduziu o risco em só 11%) e cliente no primeiro crédito com atraso desde o início | §7.5, Figuras 10 e 11 |
| 5 Siglas, Lei 13.709, artigo "o", "p." nas referências | Verificados na versão atual; o texto já estava correto | Listas, §4.4, §6.6, Referências |
| 5 Apêndice A: código e expressões | Corrigido o erro que removia os asteriscos dos curingas (OFI_\*/RTA_\*/\*.xlsx); os sinais de atribuição e o colchete de pago_dates conferidos | Apêndice A |
| 5 Tempos verbais | Referências futuras convertidas para o pretérito após a conclusão dos Sprints 5 e 6 | Caps. 1, 2, 6, 7 e 8 |
| 5 Paginação da ficha catalográfica | Será harmonizada na versão final, junto com a nova ficha catalográfica | Pré-textuais |
