"""Linha de comando (alternativa à interface):

    python -m simulador importar --tipo saidas "C:/pasta/Saídas Parte 1.xlsx" "C:/pasta/Saídas Parte 2.xlsx"
    python -m simulador beneficios [--politica cadastro|regra|cadastro_validado]
    python -m simulador resultado
    python -m simulador exportar [--linhas 2025 2027 2033]
    python -m simulador status
    python -m simulador modelo [--pasta C:/destino]       (planilhas modelo vazias para o cliente)
"""
import argparse
import glob

from . import banco
from .beneficios import processar_beneficios, resumo_beneficios
from .config import Configuracao
from .exportacao import exportar_tudo
from .importacao import TIPOS, importar
from .modelo import gerar_modelos_na_pasta
from .simulacao import exportar_linhas, processar_resultado


def main() -> None:
    import sys
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="simulador")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("importar"); a.add_argument("--tipo", choices=list(TIPOS), required=True); a.add_argument("arquivos", nargs="+")
    a.add_argument("--acrescentar", action="store_true", help="não apaga a importação anterior do mesmo tipo")
    b = sub.add_parser("beneficios"); b.add_argument("--politica", choices=["cadastro", "regra", "cadastro_validado"])
    sub.add_parser("resultado")
    e = sub.add_parser("exportar"); e.add_argument("--linhas", nargs="*", type=int, default=[])
    sub.add_parser("status")
    m = sub.add_parser("modelo"); m.add_argument("--pasta", default="data/modelos")
    ap.add_argument("--projeto", default="", help="pasta do projeto do cliente (usa a config dele: <projeto>/config)")
    args = ap.parse_args()
    con = banco.conectar(); cfg = Configuracao(projeto=args.projeto or None)
    if args.cmd == "importar":
        arqs = [f for p in args.arquivos for f in (glob.glob(p) or [p])]
        for r in importar(arqs, args.tipo, con, substituir=not args.acrescentar, cfg=cfg):
            print(f"{r['situacao']:<8} {r['arquivo']} [{r['aba']}] – {r['linhas']:,} linhas".replace(",", "."))
            for av in r["avisos"]: print("   aviso:", av)
    elif args.cmd == "beneficios":
        print(resumo_beneficios(processar_beneficios(con, cfg, args.politica)).to_string(index=False))
    elif args.cmd == "resultado":
        print(processar_resultado(con, cfg, progresso=lambda p, m: print(f"{p:5.0%} {m}")))
    elif args.cmd == "exportar":
        for f in exportar_tudo(con, cfg=cfg) + (exportar_linhas(con, cfg, args.linhas) if args.linhas else []): print(f)
    elif args.cmd == "modelo":
        for f in gerar_modelos_na_pasta(args.pasta): print(f)
    elif args.cmd == "status":
        for k, v in sorted(banco.situacao_etapas(con).items()): print(k, *v)
    con.close()


if __name__ == "__main__":
    main()
