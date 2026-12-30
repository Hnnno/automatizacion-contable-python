"""La muestra del conciliador debe seguir cerrando de ambos lados."""

from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATOS = ROOT / "05_conciliador_extracto_bancario" / "datos_entrada"


def test_muestra_concilia_saldos_iguales(conciliador, tmp_path):
    saldo_ini_b, banco = conciliador.leer(DATOS / "extracto_banco.csv", "credito", "debito", "Banco")
    saldo_ini_l, libro = conciliador.leer(DATOS / "libro_banco_interno.csv", "ingreso", "egreso", "Libro")
    conciliados, diferencias, pend_banco, pend_libro = conciliador.conciliar(banco, libro)

    saldo_banco = saldo_ini_b + banco["importe"].sum()
    saldo_libro = saldo_ini_l + libro["importe"].sum()
    pend_l_sum = sum(libro.at[i, "importe"] for i in pend_libro)
    pend_b_sum = sum(banco.at[i, "importe"] for i in pend_banco)
    dif_sum = sum(libro.at[il, "importe"] - banco.at[ib, "importe"] for ib, il in diferencias)
    conc_b = saldo_banco + pend_l_sum
    conc_l = saldo_libro + pend_b_sum - dif_sum

    assert abs(conc_b - conc_l) < 0.01
    assert abs(conc_b - 1_273_550.00) < 0.01
    assert len(conciliados) == 10
    assert len(diferencias) == 1
    assert len(pend_banco) == 3
    assert len(pend_libro) == 2

    salida = tmp_path / "Reporte_Conciliacion_Automatica.xlsx"
    conciliador.exportar(
        {
            "banco": banco,
            "libro": libro,
            "conciliados": conciliados,
            "diferencias": diferencias,
            "pend_banco": pend_banco,
            "pend_libro": pend_libro,
            "saldo_banco": saldo_banco,
            "saldo_libro": saldo_libro,
        },
        salida,
    )
    assert salida.is_file()
    assert salida.stat().st_size > 0
