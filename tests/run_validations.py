import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import server


class ConsultaDataTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.store = server.ConsultaDataStore(server.DATA_FILES)
        cls.store.load()
        if not cls.store.ready:
            raise RuntimeError(f"Base nao carregou para os testes: {cls.store.errors}")

    def test_existing_code_returns_complete_fields(self):
        selected_tipo = None
        selected_code = None
        for tipo, mapping in self.store.index.items():
            for codigo, registros in mapping.items():
                if registros:
                    selected_tipo = tipo
                    selected_code = codigo
                    break
            if selected_code:
                break

        self.assertIsNotNone(selected_tipo, "Nao foi possivel encontrar codigo indexado para teste")
        self.assertIsNotNone(selected_code, "Nao foi possivel encontrar codigo indexado para teste")

        payload = self.store.consultar(selected_tipo, [selected_code])
        self.assertEqual(payload["total_codigos"], 1)
        self.assertGreater(payload["total_registros"], 0)

        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"])
        self.assertGreater(len(resultado["registros"]), 0)

        primeiro = resultado["registros"][0]["registro"]
        for field in server.REQUIRED_FIELDS:
            self.assertIn(field, primeiro)
            self.assertTrue(str(primeiro[field]).strip(), f"Campo obrigatorio vazio: {field}")

        completos = resultado["registros"][0]["campos_completos"]
        self.assertTrue(completos, "Campos completos nao foram retornados")
        for key, value in completos.items():
            self.assertTrue(str(key).strip(), "Chave vazia em campos completos")
            self.assertTrue(str(value).strip(), "Valor vazio em campos completos")

    def test_non_existing_code_returns_clear_message(self):
        code = "99999999"
        while code in self.store.index["NCM"]:
            code = str(int(code) - 1).zfill(8)

        payload = self.store.consultar("NCM", [code])
        resultado = payload["resultados"][0]
        self.assertFalse(resultado["encontrado"])
        self.assertEqual(resultado["mensagem"], "Codigo nao encontrado na base de dados")

    def test_ncm_zero_padding_works(self):
        target = None
        for code in self.store.index["NCM"].keys():
            if code.startswith("0"):
                target = code
                break

        if not target:
            self.skipTest("Nenhum NCM com zero a esquerda disponivel para validacao")

        query = target.lstrip("0") or "0"
        payload = self.store.consultar("NCM", [query])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"])
        self.assertEqual(resultado["codigo_normalizado"], target)

    def test_progressive_ncm_search_2_digits(self):
        payload = self.store.consultar("NCM", ["08"])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"], "Busca por capitulo deve retornar resultados")
        self.assertTrue(resultado["codigo_normalizado"].startswith("08"))
        self.assertGreater(len(resultado["registros"]), 0)
        self.assertIn("capitulo", resultado)
        self.assertEqual(resultado["capitulo"]["codigo"], "08")
        for item in resultado["registros"][:30]:
            self.assertTrue(item["registro"]["NCM/NBS"].startswith("08"))

    def test_progressive_ncm_search_4_digits(self):
        payload = self.store.consultar("NCM", ["0805"])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"], "Busca por 4 digitos deve retornar resultados")
        self.assertEqual(resultado["codigo_normalizado"], "0805")
        self.assertGreater(len(resultado["registros"]), 0)
        self.assertIn("capitulo", resultado)
        self.assertEqual(resultado["capitulo"]["codigo"], "08")
        for item in resultado["registros"][:30]:
            self.assertTrue(item["registro"]["NCM/NBS"].startswith("0805"))

    def test_progressive_ncm_search_8_digits_exact(self):
        payload = self.store.consultar("NCM", ["08052900"])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"])
        self.assertEqual(resultado["codigo_normalizado"], "08052900")
        self.assertEqual(len(resultado["registros"]), 3)
        self.assertIn("capitulo", resultado)
        self.assertEqual(resultado["capitulo"]["codigo"], "08")

    def test_progressive_ncm_search_6_digits(self):
        payload = self.store.consultar("NCM", ["080529"])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"], "Busca por 6 digitos deve retornar resultados")
        self.assertEqual(resultado["codigo_normalizado"], "080529")
        self.assertGreater(len(resultado["registros"]), 0)
        self.assertIn("capitulo", resultado)
        self.assertEqual(resultado["capitulo"]["codigo"], "08")
        for item in resultado["registros"][:30]:
            self.assertTrue(item["registro"]["NCM/NBS"].startswith("080529"))

    def test_ncm_payload_includes_main_title_and_hierarchical_description(self):
        payload = self.store.consultar("NCM", ["08052900"])
        resultado = payload["resultados"][0]
        self.assertIn("titulo_principal", resultado)
        self.assertIn("descricao_hierarquica", resultado)
        self.assertTrue(str(resultado["titulo_principal"]).strip())
        self.assertTrue(str(resultado["descricao_hierarquica"]).strip())

    def test_specific_code_08052900_returns_exact_count(self):
        payload = self.store.consultar("NCM", ["08052900"])
        resultado = payload["resultados"][0]
        self.assertTrue(resultado["encontrado"], "08052900 deveria existir na base")
        self.assertEqual(len(resultado["registros"]), 3, "08052900 deve retornar exatamente 3 registros reais")

    def test_no_duplicate_records_in_same_code(self):
        payload = self.store.consultar("NCM", ["08052900"])
        registros = payload["resultados"][0]["registros"]

        signatures = set()
        for item in registros:
            row = item["registro"]
            sig = tuple(row.get(field, "") for field in server.REQUIRED_FIELDS)
            self.assertNotIn(sig, signatures, "Registro duplicado detectado para o mesmo codigo")
            signatures.add(sig)


class ErrorHandlingTests(unittest.TestCase):
    def test_missing_file_returns_friendly_error(self):
        missing = Path("arquivo_que_nao_existe.xlsx")
        store = server.ConsultaDataStore([missing])
        store.load()
        self.assertFalse(store.ready)
        self.assertTrue(store.errors)
        self.assertIn("Arquivo nao encontrado", store.errors[0])

    def test_corrupted_file_returns_clear_error(self):
        corrupted_path = ROOT / "tests" / "_corrompido_fixture.xlsx"
        try:
            corrupted_path.write_bytes(b"nao-e-um-xlsx-valido")
            store = server.ConsultaDataStore([corrupted_path])
            store.load()
            self.assertFalse(store.ready)
            self.assertTrue(store.errors)
            self.assertIn("Arquivo corrompido", store.errors[0])
        finally:
            if corrupted_path.exists():
                corrupted_path.unlink()


class FrontendRulesTests(unittest.TestCase):
    def test_fullscreen_before_search_rule_is_present(self):
        css = Path("front/styles.css").read_text(encoding="utf-8")
        self.assertIn("body:not(.has-search) .main-content", css)
        self.assertIn("min-height: calc(100vh - 220px);", css)
        self.assertIn("body.has-search .hero-section", css)

    def test_transition_to_results_after_search_rule_is_present(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        self.assertIn('document.body.classList.add("has-search")', js)
        self.assertIn('document.body.classList.add("results-ready")', js)
        self.assertIn('exportActionsEl.classList.toggle("hidden", totalRegistros <= 0)', js)

    def test_dynamic_row_expansion_rules_are_present(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        css = Path("front/styles.css").read_text(encoding="utf-8")

        self.assertIn("function toggleRow(rowId, summaryRow)", js)
        self.assertIn('closeActiveDetail()', js)
        self.assertIn('cardsContainerEl.addEventListener("click"', js)
        self.assertIn('cardsContainerEl.addEventListener("keydown"', js)
        self.assertIn('class="summary-row"', js)
        self.assertIn('class="detail-row"', js)

        self.assertIn(".summary-row", css)
        self.assertIn("cursor: pointer;", css)
        self.assertIn(".detail-row.expanded .detail-content", css)

    def test_chapter_and_reduction_rendering_hooks_are_present(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        css = Path("front/styles.css").read_text(encoding="utf-8")

        self.assertIn("function formatReduction(value)", js)
        self.assertIn("resultados.forEach((resultado, resultIndex)", js)
        self.assertIn('resultado.capitulo || null', js)
        self.assertIn("resultado.titulo_principal", js)
        self.assertIn("main-title", css)
        self.assertIn("Capítulo:", js)
        self.assertIn("chapter-line", css)

    def test_summary_table_shows_cclasstrib(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        self.assertIn("<th class=\"col-cclass\">CCLASSTRIB</th>", js)
        self.assertIn('row["CCLASSTRIB"]', js)

    def test_summary_table_layout_controls_are_present(self):
        css = Path("front/styles.css").read_text(encoding="utf-8")
        self.assertIn("table-layout: fixed;", css)
        self.assertIn("text-overflow: ellipsis;", css)
        self.assertIn("white-space: nowrap;", css)
        self.assertIn(".result-table th.col-cclass", css)

    def test_old_all_fields_block_removed(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        self.assertNotIn("Registro ${index + 1} - Todos os campos", js)

    def test_required_field_list_is_complete(self):
        js = Path("front/app.js").read_text(encoding="utf-8")
        for field in server.REQUIRED_FIELDS:
            self.assertIn(field, js)


if __name__ == "__main__":
    unittest.main(verbosity=2)
