"""Comentário por grupo de contas da DRE com créditos (dre_creditos.py): crédito hoje (PIS/COFINS), na reforma (CBS/IBS – LC 214/2025 com a
LC 227/2026) e pontos de atenção na legislação. Textos genéricos (valem para qualquer cliente); os números de cada cliente (EFD, ECD,
simulação) entram no próprio slide.

Por projeto (config do projeto):
- textos_despesas_alias.csv (grupo_modelo;texto): nome do subtotal/rubrica do modelo de DRE do cliente → grupo de texto (chave de TEXTOS).
  Com o arquivo, ele substitui o ALIAS padrão inteiro;
- textos_despesas_complemento.csv (grupo;secao;posicao;texto): fatos e premissas do cliente nos textos – secao = titulo, hoje, reforma ou
  atencao; posicao vazia = acrescenta no fim, número = insere nessa posição (1 = primeira), "substituir" = as linhas do arquivo com
  substituir formam a seção inteira.
"""
from __future__ import annotations

import copy

TEXTOS = {
    "QUEBRAS": dict(
        titulo="Quebras e perdas de estoque",
        hoje=["Perda de mercadoria não gera crédito de PIS/COFINS; o crédito da compra de bem furtado, roubado, inutilizado, deteriorado ou "
              "destruído deve ser estornado (Lei 10.833/2003, art. 3º, §13).",
              "No ICMS, o estorno do crédito segue a legislação de cada estado (LC 87/1996, art. 21, IV e RICMS de cada estado).",
              "Provisão para quebra não é perda efetiva: só há estorno na baixa do estoque (LC 87/1996, art. 21, IV)."],
        reforma=["O crédito de IBS/CBS da mercadoria perdida (perecimento, deterioração, roubo, furto ou extravio) é estornado – LC 214/2025, "
                 "art. 47, §§6º e 7º.",
                 "Na simulação, o estorno é a perda × alíquota média de crédito das compras do ano, por isso o crédito de 2027 em diante é negativo (LC 214/2025, art. 47, §6º).",
                 "Com a alíquota cheia de 2033, o estorno pesa mais que o PIS/COFINS de hoje (LC 214/2025, art. 47, §6º)."],
        atencao=["Recuperação de avaria (ressarcimento do fornecedor): se for desconto ou abatimento, reduz o crédito da compra – definir a natureza.",
                 "Controle documental da perda (laudo, boletim, inventário) para sustentar o estorno só no valor efetivamente perdido.",
                 "Quebra 'normal' de inventário também é perda: não há exceção de índice tolerável no texto da LC 214."]),
    "EMBALAGENS": dict(
        titulo="Embalagens",
        hoje=["Crédito de PIS/COFINS sobre embalagem só como insumo (Lei 10.833, art. 3º, II), com o conceito de essencialidade e relevância "
              "(STJ, REsp 1.221.170 – Tema 779).",
              "Para o comércio varejista, o CARF tende a negar o crédito de sacolas e embalagens de apresentação; embalagens de produtos fracionados "
              "na loja (padaria, açougue, hortifrúti) têm argumento mais forte (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Bem adquirido e usado na atividade: crédito integral de IBS/CBS (LC 214, art. 47) – fim da discussão sobre insumo.",
                 "Sacola cobrada do cliente é venda de mercadoria: débito de IBS/CBS sobre o valor cobrado (LC 214/2025, art. 4º)."],
        atencao=["Conferir a NCM e o cClassTrib das embalagens compradas (algumas podem ter redução de alíquota, o que reduz o crédito).",
                 "Fornecedor do Simples: crédito limitado ao IBS/CBS informado no documento."]),
    "REMUNERACOES": dict(
        titulo="Remunerações e encargos",
        hoje=["Salários, horas extras, adicionais, provisões de férias e 13º e encargos (INSS, FGTS) não são aquisição de bem ou serviço: "
              "sem crédito de PIS/COFINS.",
              "Exceção: mão de obra temporária contratada de pessoa jurídica é serviço – crédito só se for insumo (raro no comércio) (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Relação de emprego, administradores e estagiários ficam fora do IBS/CBS (LC 214/2025, art. 6º, I): sem débito e sem crédito.",
                 "Serviços temporários e terceirização via pessoa jurídica passam a gerar crédito integral de IBS/CBS (art. 47)."],
        atencao=["A reforma do consumo não muda os encargos sobre a folha (INSS, FGTS) – efeito zero nestas linhas.",
                 "Pró-labore e comissões pagas a pessoa física não geram crédito; comissão a representante PJ gera.",
                 "Separar 'Serviços temporários' (PJ, com crédito) da folha própria na conta contábil."]),
    "BENEFICIOS": dict(
        titulo="Benefícios a empregados",
        hoje=["Quando a EFD credita PIS/COFINS sobre vale-transporte e alimentação do trabalhador (F100, natureza 13) (Lei 10.833/2003, art. 3º, X):",
              "A Lei 10.833/2003, art. 3º, X, só admite esse crédito para empresas de limpeza, conservação e manutenção – para o comércio há "
              "risco de glosa (5 anos).",
              "Plano de saúde, eventos e seguros de vida: sem crédito hoje (Lei 10.833/2003, art. 3º)."],
        reforma=["Uso e consumo pessoal não gera crédito (LC 214, art. 57), com exceções no §3º, IV: alimentação e vale-alimentação/refeição "
                 "sem exigir convenção (alínea 'h', redação da LC 227/2026); plano de saúde e educação só com previsão em acordo ou convenção "
                 "coletiva (alíneas 'f' e 'g').",
                 "Plano de saúde: sem previsão em acordo ou convenção coletiva não há crédito na reforma – o IBS/CBS do plano "
                 "fica no custo (LC 214/2025, art. 57, §3º, IV, 'f').",
                 "Uniformes e EPI: crédito integral; transporte público coletivo (vale-transporte) tem redução de 100% das alíquotas – não há IBS/CBS a "
                 "creditar (LC 214/2025, art. 57, §3º). Hoje o transporte municipal já tem PIS/COFINS zero (Lei 12.860/2013)."],
        atencao=["Crédito do vale-refeição/alimentação: pelo IBS/CBS informado pela emissora (regime de serviços financeiros) – depende de regulamento.",
                 "Plano de saúde: se for incluído na convenção, o crédito é proporcional à parte paga pela empresa (art. 238).",
                 "Eventos sociais e acidentes de clientes: uso pessoal ou sem aquisição tributada – sem crédito."]),
    "DOACOES": dict(
        titulo="Doações",
        hoje=["Doação não gera crédito de PIS/COFINS; no ICMS, a doação de mercadoria é saída tributada ou exige estorno, conforme o estado (Lei 10.833/2003, art. 3º e RICMS de cada estado).",
              "Dedutibilidade no IRPJ/CSLL só para entidades qualificadas (Lei 9.249/1995, art. 13) – tema fora do escopo."],
        reforma=["Doação sem contraprestação não tem IBS/CBS (LC 214, art. 6º, VIII), mas o crédito do bem doado é estornado (§2º) – ou o "
                 "doador tributa a doação pelo valor de mercado.",
                 "Doação em dinheiro: sem efeito (LC 214/2025, art. 4º)."],
        atencao=["Identificar se a conta tem doação de mercadorias (estorno) ou em dinheiro (sem efeito).",
                 "Doações recebidas (ativo) não são receita tributável pelo IBS/CBS."]),
    "PLR": dict(
        titulo="Participação nos lucros (PLR)",
        hoje=["PLR (Lei 10.101/2000) não é aquisição de bem ou serviço: sem crédito de PIS/COFINS (Lei 10.833/2003, art. 3º, §2º, I)."],
        reforma=["Fora do campo do IBS/CBS (relação de emprego – LC 214, art. 6º, I): sem débito e sem crédito."],
        atencao=["Sem efeito da reforma do consumo; manter a linha pelo valor contábil."]),
    "OCUPACAO": dict(
        titulo="Despesas de ocupação (aluguel, condomínio e IPTU)",
        hoje=["Aluguel de imóvel pago a pessoa jurídica gera crédito de PIS/COFINS (Lei 10.833, art. 3º, IV).",
              "Vedação: aluguel de imóvel que já integrou o patrimônio da própria empresa locatária (Lei 10.865/2004, art. 31, §3º) – imóvel de "
              "sócio ou de outra empresa do grupo que nunca foi da locatária não entra na vedação.",
              "IPTU e taxas: crédito na EFD (F100) tem base legal frágil (tributo não é aluguel) (Lei 10.833/2003, art. 3º, IV)."],
        reforma=["Locação de imóvel com redução de 70% da alíquota (LC 214, art. 261, parágrafo único) e crédito ao locatário contribuinte.",
                 "Locador pessoa física só é contribuinte acima dos limites do art. 251 (receita de locação e número de imóveis): abaixo disso, sem crédito.",
                 "Condomínio edilício não é contribuinte (art. 26): sem crédito."],
        atencao=["Contratos firmados antes da reforma: o locador pode optar pelo regime de transição (art. 487) – confirmar o efeito no crédito do locatário.",
                 "A vedação do art. 31, §3º, da Lei 10.865 não tem equivalente expresso na LC 214 – a variação do crédito de CBS/IBS com e sem a "
                 "restrição está no slide da premissa de locação.",
                 "Aluguel variável (% do faturamento) segue a mesma regra; ressarcimento de IPTU pelo locatário integra o valor da locação."]),
    "UTILIDADES": dict(
        titulo="Utilidades e energia",
        hoje=["Energia elétrica consumida nos estabelecimentos gera crédito de PIS/COFINS (Lei 10.833, art. 3º, III).",
              "Mercado livre: a energia vem por NF-e da comercializadora e a TUSD pela fatura da distribuidora – as duas dão crédito de 9,25%; "
              "conferir se as duas estão na EFD (C500 e documentos da comercializadora) (Lei 10.833/2003, art. 3º, III).",
              "Água e esgoto: crédito na EFD (F100, nat. 13) só como insumo; óleo diesel do gerador creditado como energia térmica (nat. 04) – base "
              "frágil: o art. 3º, III, trata da energia consumida, não do combustível que a gera (risco de glosa) (Lei 10.833/2003, art. 3º, II e III)."],
        reforma=["Energia, água, gás e telecomunicações: crédito integral de IBS/CBS (art. 47) e fim do ICMS embutido (ICMS-energia e comunicação).",
                 "Combustíveis e GLP no monofásico ad rem: CBS em R$ por litro/kg (diesel R$ 0,3515/l – Portaria MF 3.074/2026) e crédito para uso na atividade (art. 180).",
                 "Cativo ou mercado livre: mesmo direito ao crédito integral de CBS/IBS (energia e TUSD); o ganho vem do fim do ICMS sobre a energia (LC 214/2025, art. 47)."],
        atencao=["Energia, água e gás: o ICMS de energia e gás sai da tarifa pelo cronograma (2029 a 2033); o ganho ou a perda é o crédito de "
                 "CBS/IBS menos o crédito de PIS/COFINS de hoje.",
                 "Se a energia do mercado livre não estiver na EFD, avaliar a retificação – crédito extemporâneo (5 anos).",
                 "Contratos do mercado livre: conferir se o preço é líquido (CBS/IBS por fora, com crédito) ou se há revisão do preço pela mudança "
                 "de tributos.",
                 "Ressarcimentos de energia e água recebidos de terceiros (lojistas, condôminos) reduzem o custo – avaliar se há débito na refaturação."]),
    "MANUTENCAO": dict(
        titulo="Manutenção preventiva e corretiva",
        hoje=["Crédito de PIS/COFINS sobre manutenção só como insumo, e insumo só existe na produção de bens ou na prestação de serviços (Lei 10.833, "
              "art. 3º, II); na revenda, a RFB (Parecer Normativo Cosit 5/2018) e a maioria do CARF negam – no varejo, defensável só na produção "
              "própria (ex.: padaria, açougue). Crédito de manutenção tomado na EFD (F100, nat. 02 e 03): risco de glosa (5 anos).",
              "Locação de máquinas e equipamentos de PJ gera crédito (art. 3º, IV); manutenção predial, em regra, não."],
        reforma=["Crédito amplo: serviços e materiais de manutenção, inclusive predial e de ar-condicionado, geram crédito integral de IBS/CBS (art. 47).",
                 "Manutenção de veículo de uso pessoal: sem crédito (art. 57)."],
        atencao=["Manutenção que aumenta a vida útil (benfeitoria) é imobilizado: crédito na aquisição, não na despesa.",
                 "Prestador do Simples: crédito limitado ao IBS/CBS informado no documento.",
                 "Obras e reformas de imóveis: regime de bens imóveis (redução de 50%) – enquadramento a confirmar."]),
    "MPRO": dict(
        titulo="Manutenção – projetos e obras",
        hoje=["Mesmas regras da manutenção: crédito de PIS/COFINS só se insumo; serviços de engenharia e projetos de loja, em regra, sem crédito (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Crédito integral de IBS/CBS sobre serviços e materiais (art. 47)."],
        atencao=["Projetos que geram benfeitoria devem ser capitalizados – crédito integral na aquisição (crédito imediato do imobilizado).",
                 "Obras: verificar enquadramento no regime de bens imóveis (redução de 50%)."]),
    "TI": dict(
        titulo="Serviços de TI",
        hoje=["Locação de equipamentos de TI gera crédito como aluguel de máquinas e equipamentos (F100, nat. 06) (Lei 10.833/2003, art. 3º, IV).",
              "Licença de uso de software não é aluguel de máquina: o crédito sobre software tem base frágil (risco). Telefonia e dados: sem crédito (Lei 10.833/2003, art. 3º, IV)."],
        reforma=["Crédito integral de IBS/CBS sobre software, suporte, sustentação, locação de equipamentos e telecomunicações (art. 47); "
                 "fim do ICMS-comunicação embutido.",
                 "Software ou serviço de empresa no exterior: IBS/CBS na importação de serviço, com crédito (arts. 231 e seguintes) (LC 214/2025)."],
        atencao=["Plataformas estrangeiras sem representante: o adquirente recolhe o IBS/CBS da importação – controlar para não perder o crédito.",
                 "Material de informática de uso administrativo: crédito integral na reforma (hoje sem crédito)."]),
    "EXPEDIENTE": dict(
        titulo="Material de expediente",
        hoje=["Material de escritório não é insumo: sem crédito de PIS/COFINS (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Fim da restrição ao uso e consumo: crédito integral de IBS/CBS (art. 47), exceto bens de uso pessoal (art. 57)."],
        atencao=["Fornecedor do Simples: crédito limitado ao IBS/CBS informado."]),
    "CONSUMO": dict(
        titulo="Segurança alimentar e material de consumo",
        hoje=["Material operacional (bandejas, caixas, gaiolas, pallets) e de limpeza: crédito de PIS/COFINS só como insumo – crédito tomado na EFD "
              "(F100, nat. 02) tem risco (Lei 10.833/2003, art. 3º, II).",
              "Coleta de lixo e controle de pragas: exigidos pela vigilância sanitária, mas o insumo por imposição legal (STJ, Tema 779) vale para a "
              "produção de bens e a prestação de serviços – na revenda a RFB nega (Parecer Normativo Cosit 5/2018); defensável só na produção "
              "própria. Crédito da coleta tomado na EFD (nat. 13): risco de glosa (5 anos)."],
        reforma=["Crédito integral de IBS/CBS sobre materiais e serviços (art. 47).",
                 "Produtos de limpeza com redução de 60% (Anexo VIII) geram crédito menor – a alíquota do fornecedor define o crédito (LC 214/2025, Anexo VIII)."],
        atencao=["Coleta de lixo por órgão público (taxa) não gera crédito; por empresa privada, sim.",
                 "Material de cozinha de refeitório próprio: crédito pela alimentação no estabelecimento (art. 57, §3º, IV)."]),
    "PERDAS": dict(
        titulo="Prevenção de perdas",
        hoje=["Segurança, vigilância e inventário terceirizados: crédito de PIS/COFINS só como insumo, que não existe na revenda (Lei 10.833/2003, "
              "art. 3º, II; Parecer Normativo Cosit 5/2018) – o CARF nega no comércio."],
        reforma=["Crédito integral de IBS/CBS sobre os serviços de segurança, vigilância e inventário (art. 47)."],
        atencao=["Vigilância e segurança: cessão de mão de obra – conferir a retenção e o destaque do IBS/CBS na nota.",
                 "Caixas, gaiolas e pallets: bens de uso na atividade, com crédito integral."]),
    "JURIDICAS": dict(
        titulo="Despesas jurídicas",
        hoje=["Provisões, reversões e indenizações (trabalhistas, consumidor, extrajudiciais) não são aquisição: sem crédito (Lei 10.833/2003, art. 3º).",
              "Honorários advocatícios e assessoria jurídica: sem crédito de PIS/COFINS (não é insumo) (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Provisões e indenizações continuam fora do campo do IBS/CBS (sem fornecimento) (LC 214/2025, art. 4º).",
                 "Honorários e assessoria jurídica/contábil: crédito integral; a sociedade de advogados pode ter redução de 30% (art. 127) – o "
                 "crédito acompanha a alíquota do fornecedor.",
                 "Custas judiciais são taxas: sem IBS/CBS (LC 214/2025, art. 4º)."],
        atencao=["Seguro garantia judicial: regime de serviços financeiros (art. 233).",
                 "Advogado pessoa física não contribuinte: sem crédito."]),
    "SERVICOS": dict(
        titulo="Serviços prestados e consultorias",
        hoje=["Assessorias, consultorias, auditoria e serviços de PJ: sem crédito de PIS/COFINS no comércio (não são insumo) (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Crédito integral de IBS/CBS (art. 47) – um dos maiores ganhos da reforma nas despesas.",
                 "Profissões intelectuais (auditoria, contabilidade, engenharia, consultoria econômica) podem ter redução de 30% (art. 127): "
                 "muda só o valor do crédito, não o resultado."],
        atencao=["Fornecedor do Simples: crédito limitado ao IBS/CBS informado (art. 47, §9º) – mapear os prestadores.",
                 "Serviços de partes relacionadas: valor de mercado como base (LC 214/2025, art. 12, §4º; partes relacionadas no art. 5º, §3º) e documentação do serviço prestado."]),
    "LEGAIS": dict(
        titulo="Despesas legais (impostos, taxas e contribuições)",
        hoje=["Impostos e taxas não são aquisição: sem crédito – crédito de PIS/COFINS tomado na EFD sobre impostos e taxas municipais "
              "(alvarás – F100, nat. 13) tem base legal frágil (risco de glosa) (Lei 10.833/2003, art. 3º).",
              "Contribuições associativas: sem crédito (Lei 10.833/2003, art. 3º)."],
        reforma=["Tributos, taxas e emolumentos continuam fora do campo do IBS/CBS: sem crédito (LC 214/2025, art. 4º).",
                 "Assessoria imobiliária e administrativa (serviços): crédito integral (LC 214/2025, art. 47)."],
        atencao=["Rever o crédito de PIS/COFINS tomado sobre alvarás e taxas, se houver (exposição de até 5 anos).",
                 "Licenciamento de veículos: taxa, sem efeito."]),
    "VIAGENS": dict(
        titulo="Despesas com viagens",
        hoje=["Hospedagem, refeições, passagens, condução, pedágios e diárias: sem crédito de PIS/COFINS (Lei 10.833/2003, art. 3º).",
              "Combustível e aluguel de veículos: sem crédito no comércio (combustível monofásico) (Lei 10.833/2003, art. 3º e Lei 10.865/2004 (monofásico))."],
        reforma=["Bares e restaurantes: redução de 40% e crédito vedado ao adquirente (LC 214/2025, arts. 275 e 276) – o IBS/CBS vira custo. Hotelaria: "
                 "regime específico com redução de 40% e crédito vedado ao adquirente (LC 214/2025, arts. 277 e 283) – o IBS/CBS da hospedagem vira custo.",
                 "Diárias pagas ao empregado: fora do campo (sem fornecimento) (LC 214/2025, art. 4º)."],
        atencao=["Passagens aéreas e transporte de passageiros: regime e crédito por modal ainda a confirmar no regulamento.",
                 "Pedágio (concessão rodoviária): crédito a confirmar.",
                 "Despesa de viagem de uso pessoal: sem crédito (art. 57)."]),
    "TRIBUTARIAS": dict(
        titulo="Despesas tributárias",
        hoje=["ICMS não recuperável (crédito do imobilizado, diferencial de alíquota) é custo; recuperação fiscal e atualização são receitas "
              "não recorrentes do sistema atual.",
              "Honorários sobre recuperação de impostos: serviço, sem crédito hoje (Lei 10.833/2003, art. 3º)."],
        reforma=["O ICMS não recuperável cai com o ICMS (90% a 60% de 2029 a 2032) e some em 2033 (EC 132/2023, art. 128 do ADCT).",
                 "Recuperações de PIS/COFINS/ICMS do sistema atual tendem a acabar; na simulação ficam pelo valor contábil (sem efeito).",
                 "Honorários: crédito integral de IBS/CBS (LC 214/2025, art. 47)."],
        atencao=["Saldo credor de ICMS acumulado em 2032 vira crédito a compensar com o IBS (EC 132) – controlar o saldo.",
                 "Multas e autos de infração: sem efeito."]),
    "IFRS": dict(
        titulo="Ajustes do IFRS 16",
        hoje=["Estorno do aluguel, depreciação do direito de uso e juros do arrendamento são ajustes contábeis: o crédito de PIS/COFINS é calculado "
              "sobre o aluguel pago (Lei 10.833/2003, art. 3º, IV e Lei 12.973/2014)."],
        reforma=["Sem efeito próprio: o IBS/CBS (e o crédito) incide sobre a locação contratada, não sobre os lançamentos do IFRS 16 (LC 214/2025, art. 4º)."],
        atencao=["Conciliar o aluguel pago (base do crédito) com as linhas do IFRS 16 para não contar duas vezes."]),
    "MARKETING": dict(
        titulo="Marketing",
        hoje=["Marketing não gera crédito de PIS/COFINS no comércio (o CARF nega publicidade como insumo) (Lei 10.833/2003, art. 3º, II; STJ, Tema 779).",
              "Verbas de fornecedores (eventos, encartes, cartão presente) são receitas: PIS/COFINS sobre elas conforme a natureza (Lei 10.833/2003, art. 1º)."],
        reforma=["Crédito integral de IBS/CBS sobre agências, produção, outdoor, encartes, influenciadores PJ e comunicação visual (art. 47).",
                 "Mídia em TV aberta, rádio e jornais: imunidade (art. 9º) – sem IBS/CBS e sem crédito; alcance sobre o espaço publicitário a confirmar.",
                 "Brindes: débito de IBS/CBS na distribuição (art. 5º) – equivale a custo sem crédito."],
        atencao=["Influenciador pessoa física não contribuinte: sem crédito.",
                 "Verbas comerciais: se forem desconto ou ajuste de preço, reduzem o crédito das compras; se forem serviço ao fornecedor, geram débito "
                 "– definir a natureza pelos contratos.",
                 "ECAD (direitos autorais): contribuinte e crédito a confirmar."]),
    "LOGISTICA": dict(
        titulo="Despesas com logística",
        hoje=["Frete na venda gera crédito (Lei 10.833, art. 3º, IX); frete na compra de mercadoria integra o custo e gera crédito junto com ela.",
              "Frete pago a pessoa jurídica (inclusive do Simples): crédito normal de 9,25%; frete pago a transportador autônomo pessoa física: sem "
              "crédito. O crédito presumido de 75% (Lei 10.833, art. 3º, §§19–20) é só da empresa de transporte que subcontrata – não se aplica a quem "
              "contrata o frete para a própria operação.",
              "Frete entre estabelecimentos da empresa (transferência): o STJ e o CARF divergem – risco (Lei 10.833/2003, art. 3º, IX)."],
        reforma=["Transporte de cargas: crédito integral de IBS/CBS (art. 47), inclusive entre estabelecimentos.",
                 "Transportador autônomo (pessoa física) ou do Simples: crédito presumido ou limitado – a confirmar no regulamento (LC 214/2025, art. 47, §9º)."],
        atencao=["Na reforma, o crédito do frete de optante do Simples fica limitado ao IBS/CBS informado no documento.",
                 "Serviços temporários (iFood e outros): serviço com crédito integral."]),
    "SUPORTE": dict(
        titulo="Despesas com suporte à venda",
        hoje=["Transporte de valores, portal de fornecedores, correios e seguros: sem crédito de PIS/COFINS (Lei 10.833/2003, art. 3º).",
              "Locação de cofre e de POS: crédito como aluguel de máquinas e equipamentos (art. 3º, IV)."],
        reforma=["Serviços (transporte de valores, portal, cobrança): crédito integral de IBS/CBS (LC 214/2025, art. 47).",
                 "Seguros: regime de serviços financeiros, alíquota conjunta de 10,85% (2027) a 12,50% (2033) com crédito ao segurado (art. 233).",
                 "Devedores duvidosos, sobras e faltas de caixa: sem fornecimento, sem efeito (LC 214/2025, art. 4º)."],
        atencao=["Correios: condição de contribuinte da ECT a confirmar.", "Seguros: IOF continua – conferir a base do crédito.",
                 "Perda no recebimento de vendas: redução do débito só nas hipóteses de inadimplência da LC 214 (a confirmar)."]),
    "CARTAO": dict(
        titulo="Comissão de cartão de crédito (MDR)",
        hoje=["Sem crédito de PIS/COFINS sobre o MDR (posição predominante do CARF: não é insumo no comércio) (Lei 10.833/2003, art. 3º, II; STJ, Tema 779)."],
        reforma=["Serviço financeiro: regime específico com alíquota conjunta de 10,85% (2027–2028) a 12,50% (2033) – LC 214, arts. 182, "
                 "214 a 219 e 233 – com crédito ao estabelecimento.",
                 "Desde a LC 227/2026, a credenciadora tributa o MDR bruto e se credita do que paga a emissores e bandeiras."],
        atencao=["Conferir na EFD se há crédito de PIS/COFINS sobre a comissão de cartão e em qual conta está lançado.",
                 "Exigir a informação do IBS/CBS no extrato da credenciadora para sustentar o crédito.",
                 "Antecipação de recebíveis é operação de crédito (base = margem) – crédito a confirmar; fica no resultado financeiro."]),
    "OUTRAS": dict(
        titulo="Outras receitas e despesas operacionais",
        hoje=["Outras receitas operacionais: PIS/COFINS sobre a receita, conforme a natureza; recuperação de despesas e doações recebidas sem efeito (Lei 10.833/2003, art. 1º)."],
        reforma=["Receita de serviço ou de cessão (recarga, vale-gás, portal, aluguéis): débito de IBS/CBS por fora (art. 4º).",
                 "Doações recebidas e recuperações: fora do campo (LC 214/2025, art. 4º)."],
        atencao=["Identificar a natureza de cada outra receita – receitas de fornecedores podem ser desconto (reduz crédito) em vez de serviço (débito)."]),
    "HOLDING": dict(
        titulo="Despesas de holding (G&A)",
        hoje=["Despesas cobradas pela holding por nota de débito conforme contrato de rateio (pessoal, assessoria e consultoria, honorários "
              "advocatícios, aluguel e tecnologia): sem crédito de PIS/COFINS (Lei 10.833/2003, art. 3º)."],
        reforma=["Rateio por nota de débito sem IBS/CBS e sem crédito (parâmetro holding_rateio_sem_credito). Atenção: a incidência depende da "
                 "operação onerosa (LC 214/2025, art. 4º), não do documento – se a holding presta serviço centralizado (pessoal, jurídico, TI) e "
                 "cobra por rateio, há risco de fornecimento tributado: efeito neutro na empresa (crédito) e contingência na holding.",
                 "Se a holding passar a faturar serviço próprio (assessoria, consultoria, gestão) com nota fiscal, há débito na holding e crédito "
                 "na empresa; reembolso por conta e ordem só fica fora da base com a nota original em nome da empresa (art. 12, §2º, IV)."],
        atencao=["Requisitar o contrato de rateio, os critérios por rubrica, as faturas originais e os comprovantes de pagamento.",
                 "Risco de custo: se a holding pagar IBS/CBS a consultores e advogados e não recuperar, o tributo volta no rateio.",
                 "Partes relacionadas: confirmar o vínculo societário e o valor de mercado (art. 5º, IV, e art. 12, §4º)."]),
    "DEPRECIACAO": dict(
        titulo="Depreciação e amortização",
        hoje=["Crédito de PIS/COFINS sobre a depreciação de máquinas da produção e de edificações e benfeitorias (F120) ou sobre a aquisição "
              "em 1/48 avos ou integral (F130). ICMS do imobilizado pelo CIAP (1/48) (Lei 10.833/2003, art. 3º, VI e VII)."],
        reforma=["Bens já no ativo em 2026: o crédito que vinha sendo apropriado pela depreciação, amortização ou quota mensal continua, como "
                 "crédito presumido da CBS (LC 214, art. 380; Decreto 12.955/2026, art. 604).",
                 "Bens comprados a partir de 2027: crédito integral de CBS e IBS na compra (art. 47); a depreciação não gera crédito.",
                 "Amortização de direito de uso (IFRS 16) e valor justo: sem efeito (LC 214/2025, art. 4º)."],
        atencao=["Conferir se algum bem do F120/F130 tem alíquota diferenciada de CBS/IBS (máquinas, equipamentos, benfeitorias).",
                 "ICMS do imobilizado (CIAP) cai com o ICMS até 2032."]),
    "NAO_OPER": dict(
        titulo="Receitas não operacionais",
        hoje=["Venda de imobilizado: sem PIS/COFINS (receita não operacional) (Lei 10.833/2003, art. 1º, §3º, II)."],
        reforma=["Venda de bem do ativo é fornecimento: débito de IBS/CBS (art. 4º).",
                 "Baixa contábil do bem e sinistros com ressarcimento: sem efeito (LC 214/2025, art. 4º)."],
        atencao=["Planejar a venda de ativos usados – o débito passa a existir; o crédito da aquisição original não volta."]),
    "FINANCEIRO": dict(
        titulo="Resultado financeiro, IR/CSLL e itens fora da DRE operacional",
        hoje=["Receitas financeiras: PIS/COFINS de 0,65%/4% (Decreto 8.426/2015); juros e despesas financeiras sem crédito."],
        reforma=["Operações financeiras e IR/CSLL ficam fora do escopo deste estudo (a DRE da simulação para no resultado operacional).",
                 "Despesas bancárias e operações de crédito: regime de serviços financeiros (base = margem) – crédito a confirmar (LC 214/2025, art. 182 e seguintes)."],
        atencao=["Antecipação de recebíveis de cartão: crédito sobre o deságio acima da curva do DI a confirmar (arts. 182–206).",
                 "IOF permanece."]),
}

# nome do subtotal/rubrica do modelo de DRE (normalizado: sem acento, maiúsculas) → grupo de texto. Padrão genérico; o do cliente fica em
# textos_despesas_alias.csv do projeto
ALIAS = {"QUEBRAS": "QUEBRAS", "QUEBRAS E PERDAS": "QUEBRAS", "PERDAS DE ESTOQUE": "QUEBRAS", "EMBALAGENS": "EMBALAGENS",
         "REMUNERACOES": "REMUNERACOES", "DESPESAS COM PESSOAL": "REMUNERACOES", "BENEFICIOS": "BENEFICIOS", "DOACOES": "DOACOES", "PLR": "PLR",
         "DESPESAS DE OCUPACAO": "OCUPACAO", "OCUPACAO": "OCUPACAO", "ALUGUEL": "OCUPACAO", "ALUGUEIS E CONDOMINIOS": "OCUPACAO",
         "UTILIDADES E ENERGIA": "UTILIDADES", "UTILIDADES": "UTILIDADES", "MANUTENCAO": "MANUTENCAO", "SERVICOS DE TI": "TI", "TECNOLOGIA": "TI",
         "MATERIAL DE EXPEDIENTE": "EXPEDIENTE", "MATERIAL DE CONSUMO": "CONSUMO", "PREVENCAO DE PERDAS": "PERDAS",
         "DESPESAS JURIDICAS": "JURIDICAS", "SERVICOS PRESTADOS E CONSULTORIAS": "SERVICOS", "SERVICOS DE TERCEIROS": "SERVICOS",
         "DESPESAS LEGAIS": "LEGAIS", "DESPESAS COM VIAGENS": "VIAGENS", "VIAGENS": "VIAGENS", "DESPESAS TRIBUTARIAS": "TRIBUTARIAS",
         "IFRS 16": "IFRS", "MARKETING": "MARKETING", "DESPESAS COM MARKETING": "MARKETING", "DESPESAS COM LOGISTICA": "LOGISTICA",
         "LOGISTICA": "LOGISTICA", "DESPESAS COM SUPORTE A VENDA": "SUPORTE", "COMISSAO DE CARTAO DE CREDITO": "CARTAO",
         "OUTRAS RECEITAS/DESPESAS": "OUTRAS", "OUTRAS RECEITAS E DESPESAS OPERACIONAIS": "OUTRAS", "HOLDING": "HOLDING",
         "DEPRECIACAO/AMORTIZACAO": "DEPRECIACAO", "DEPRECIACAO E AMORTIZACAO": "DEPRECIACAO", "RECEITAS NAO OPERACIONAIS": "NAO_OPER",
         "RESULTADO FINANCEIRO": "FINANCEIRO", "RECEITAS FINANCEIRAS": "FINANCEIRO", "DESPESAS FINANCEIRAS": "FINANCEIRO",
         "IMPOSTO DE RENDA E CONTRIBUICAO": "FINANCEIRO", "IR E CSLL": "FINANCEIRO"}
ORDEM = list(TEXTOS)
LOCACAO = "OCUPACAO"          # grupo que recebe o slide da premissa de locação de imóveis
ARQ_ALIAS, ARQ_COMPLEMENTO = "textos_despesas_alias.csv", "textos_despesas_complemento.csv"


def alias(cfg=None) -> dict:
    """Subtotal/rubrica do modelo (normalizado) → grupo de texto: textos_despesas_alias.csv do projeto (substitui o padrão) ou ALIAS."""
    from .despesas import normaliza
    if cfg is None or not cfg.existe(ARQ_ALIAS):
        return dict(ALIAS)
    t = cfg.ler(ARQ_ALIAS)
    return {normaliza(k): str(v).strip() for k, v in zip(t["grupo_modelo"], t["texto"]) if str(k).strip() and str(v).strip() in TEXTOS}


def textos(cfg=None) -> dict:
    """TEXTOS com os complementos do projeto (textos_despesas_complemento.csv): fatos e premissas do cliente."""
    t = copy.deepcopy(TEXTOS)
    if cfg is None or not cfg.existe(ARQ_COMPLEMENTO):
        return t
    c = cfg.ler(ARQ_COMPLEMENTO)
    subst: dict = {}
    for g, sec, pos, txt in zip(c["grupo"], c["secao"], c["posicao"], c["texto"]):
        g, sec, pos, txt = str(g).strip(), str(sec).strip().lower(), str(pos).strip().lower(), str(txt).strip()
        if g not in t or sec not in ("titulo", "hoje", "reforma", "atencao") or not txt:
            continue
        if sec == "titulo":
            t[g]["titulo"] = txt
        elif pos == "substituir":
            subst.setdefault((g, sec), []).append(txt)
        elif pos.isdigit():
            t[g][sec].insert(max(int(pos) - 1, 0), txt)
        else:
            t[g][sec].append(txt)
    for (g, sec), ls in subst.items():
        t[g][sec] = ls
    return t
