"""Simulador da Reforma Tributária do Consumo (IBS/CBS por cClassTrib + Imposto Seletivo) – BMS Consultoria Tributária.

Fluxo em 3 passos:
    1. importacao.importar(...)              – lê as planilhas e grava no banco (SQLite)
    2. beneficios.processar_beneficios(...)  – valida o enquadramento nos Anexos da LC 214/2025 e define o cClassTrib final
    3. simulacao.processar_resultado(...)    – custo, margem atual, projeção 2025–2033, agregações e DRE
    + exportacao.exportar_tudo(...)          – CSVs
"""
__version__ = "1.0.0"
