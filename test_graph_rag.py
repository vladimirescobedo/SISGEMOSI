import base64
import json
from io import BytesIO
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import graph_rag
from graph_rag import (
    _document_references,
    _document_relationships,
    _extract_memorandum_fields,
    _gemini_generate_json,
    _profile_document,
    _strip_peru_annual_motto,
)


class MemorandumExtractionTests(unittest.TestCase):
    def test_extracts_standard_memorandum_fields(self):
        text = (
            "MEMORANDO MULTIPLE N° 000635-2026-MIDIS/PAE-UCVPSA\n"
            "Para\n:\nDESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01\n\n"
            "Asunto\n:\nPresentación de representante del equipo de supervisión "
            "de la Unidad de Control y vigilancia del servicio alimentario.\n\n"
            "Fecha Elaboración : San Isidro, 17 de noviembre de 2026"
        )

        self.assertEqual(
            _extract_memorandum_fields(text),
            {
                "recipient": "DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01",
                "subject": (
                    "Presentación de representante del equipo de supervisión "
                    "de la Unidad de Control y vigilancia del servicio alimentario."
                ),
                "document_date": "San Isidro, 17 de noviembre de 2026",
                "reference_text": "",
            },
        )

    def test_does_not_match_asunto_inside_sistema(self):
        fields = _extract_memorandum_fields(
            "Sistema de gestión documental: evaluación en curso."
        )

        self.assertEqual(fields["subject"], "")

    def test_extracts_unlabelled_peruvian_header_date(self):
        fields = _extract_memorandum_fields(
            "San Isidro, 17 de noviembre del 2026\n"
            "MEMORANDO MULTIPLE N° 000633-2026-UGCTR"
        )

        self.assertEqual(
            fields["document_date"],
            "San Isidro, 17 de noviembre del 2026",
        )

    def test_removes_official_year_motto_without_removing_document_body(self):
        text = (
            '"Decenio de la Igualdad de Oportunidades para\n'
            'Mujeres y Hombres"\n'
            "«Año de la Esperanza y el Fortalecimiento»\n"
            "Asunto: Supervisión del servicio alimentario."
        )

        cleaned = _strip_peru_annual_motto(text)

        self.assertNotIn("Año de", cleaned)
        self.assertNotIn("Decenio de", cleaned)
        self.assertIn("Supervisión del servicio alimentario", cleaned)

    def test_references_only_document_numbers_in_reference_field(self):
        text = (
            "Referencia: a) Memorando N° 000161-2026-MIDIS/PAE-UA\n"
            "b) Proveído N° 007737-2026-MIDIS/PAE-DE\n\n"
            "Fecha Elaboración: San Isidro, 31 de agosto de 2026\n"
            "Consulte https://example.test/8181/verifica/inicio y la Ley "
            "N° 27269."
        )

        self.assertEqual(
            _document_references(text, "000328-2026-MIDIS/PAE-UA"),
            [
                "000161-2026-MIDIS/PAE-UA",
                "007737-2026-MIDIS/PAE-DE",
            ],
        )

    def test_profile_keeps_memorandum_fields_without_model(self):
        text = (
            "MEMORANDO MULTIPLE N° 000635-2026-MIDIS/PAE-UCVPSA\n"
            "Para : DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01\n\n"
            "Asunto : Supervisión del servicio alimentario en las unidades territoriales.\n\n"
            "Fecha Elaboración : San Isidro, 17 de noviembre de 2026"
        )
        with (
            patch.object(graph_rag, "GRAPHRAG_CHAT_PROVIDER", "ollama"),
            patch("graph_rag._generate_json", return_value={}),
        ):
            profile, _ = _profile_document(
                Path("MEMORANDO MULTIPLE-000635-2026.pdf"),
                [text],
            )

        self.assertEqual(profile["recipient"], "DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01")
        self.assertEqual(
            profile["subject"],
            "Supervisión del servicio alimentario en las unidades territoriales.",
        )
        self.assertEqual(
            profile["document_date"],
            "San Isidro, 17 de noviembre de 2026",
        )
        self.assertEqual(
            profile["central_topic"],
            profile["subject"],
        )

    def test_local_model_cannot_turn_reference_or_annual_motto_into_subject(self):
        text = (
            "MEMORANDO MULTIPLE N° 000633-2026-UGCTR\n"
            "Para : DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01\n\n"
            "Asunto :\n\n"
            "Referencia : Memorando N° 004931-2026-MIDIS/PAE-UGCTR\n\n"
            "Fecha Elaboración : San Isidro, 17 de noviembre de 2026\n"
            "«Año de la Esperanza y el Fortalecimiento»"
        )
        with (
            patch.object(graph_rag, "GRAPHRAG_CHAT_PROVIDER", "ollama"),
            patch(
                "graph_rag._generate_json",
                return_value={
                    "subject": "Referencia: Memorando N° 004931-2026-MIDIS/PAE-UGCTR",
                    "central_topic": "«Año de la Esperanza y el Fortalecimiento»",
                    "sections": [
                        "Asunto",
                        "Referencia : Memorando N° 004931-2026-MIDIS/PAE-UGCTR",
                    ],
                },
            ),
        ):
            profile, _ = _profile_document(
                Path("MEMORANDO MULTIPLE-000633-2026-UGCTR.pdf"),
                [text],
            )

        self.assertEqual(profile["recipient"], "DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01")
        self.assertEqual(profile["subject"], "")
        self.assertEqual(profile["central_topic"], "")
        self.assertEqual(
            profile["document_date"],
            "San Isidro, 17 de noviembre de 2026",
        )
        self.assertEqual(
            profile["sections"],
            ["Para", "Asunto", "Referencia", "Fecha elaboración"],
        )
        self.assertEqual(
            profile["references"],
            ["004931-2026-MIDIS/PAE-UGCTR"],
        )

    def test_gemini_uses_pdf_vision_and_ocr_text_for_scanned_memo(self):
        pdf_path = Path("MEMORANDO MULTIPLE-000633-2026-UGCTR.pdf")
        with (
            patch.object(graph_rag, "GRAPHRAG_CHAT_PROVIDER", "gemini"),
            patch.object(graph_rag, "GEMINI_API_KEY", "test-api-key"),
            patch(
                "graph_rag._generate_json",
                return_value={
                    "recipient": "DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01",
                    "subject": "Asistencia técnica a unidades territoriales.",
                    "document_date": "San Isidro, 17 de noviembre de 2026",
                    "reference_text": "Memorando N° 004931-2026-MIDIS/PAE-UGCTR",
                    "central_topic": "Asistencia técnica a unidades territoriales",
                    "extracted_text": (
                        "Asunto: Asistencia técnica a unidades territoriales.\n"
                        "«Año de la Esperanza y el Fortalecimiento»"
                    ),
                    "sections": ["Para", "Asunto", "Referencia"],
                },
            ) as generate_json,
        ):
            profile, _ = _profile_document(
                pdf_path,
                ['"Decenio de la Igualdad de Oportunidades para Mujeres y Hombres"'],
            )

        self.assertEqual(profile["recipient"], "DESTINATARIO MULTIPLE SEGÚN LISTADO ANEXO N° 01")
        self.assertEqual(profile["subject"], "Asistencia técnica a unidades territoriales.")
        self.assertEqual(
            profile["document_date"],
            "San Isidro, 17 de noviembre de 2026",
        )
        self.assertEqual(
            profile["central_topic"],
            "Asistencia técnica a unidades territoriales.",
        )
        self.assertEqual(
            profile["extracted_text"],
            "Asunto: Asistencia técnica a unidades territoriales.",
        )
        self.assertEqual(
            generate_json.call_args.kwargs["pdf_path"],
            pdf_path,
        )

    def test_gemini_request_sends_pdf_with_server_api_key(self):
        response = BytesIO(
            json.dumps(
                {
                    "outputs": [
                        {
                            "type": "text",
                            "text": '{"subject":"Asunto real"}',
                        }
                    ]
                }
            ).encode("utf-8")
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            pdf_path = Path(temp_dir) / "memo.pdf"
            pdf_path.write_bytes(b"%PDF-1.4 test")
            with (
                patch.object(graph_rag, "GEMINI_API_KEY", "test-api-key"),
                patch("graph_rag.urllib.request.urlopen", return_value=response) as urlopen,
            ):
                result = _gemini_generate_json("prompt", 10, pdf_path)

        request = urlopen.call_args.args[0]
        payload = json.loads(request.data.decode("utf-8"))
        self.assertEqual(result["subject"], "Asunto real")
        self.assertEqual(request.get_header("X-goog-api-key"), "test-api-key")
        self.assertNotIn("test-api-key", request.full_url)
        self.assertEqual(
            payload["input"][1]["data"],
            base64.b64encode(b"%PDF-1.4 test").decode("ascii"),
        )
        self.assertEqual(payload["input"][1]["mime_type"], "application/pdf")
        self.assertEqual(payload["model"], graph_rag.GEMINI_MODEL)


class DocumentRelationshipTests(unittest.TestCase):
    def test_shared_institutional_terms_do_not_create_connections(self):
        documents = [
            {
                "id": "a",
                "subject": "Programa de Alimentación Escolar - PAE",
                "central_topic": "términos temáticos en común: alimentación, escolar, programa",
                "references": [],
                "embedding": [],
            },
            {
                "id": "b",
                "subject": "Programa de Alimentación Escolar - PAE",
                "central_topic": "términos temáticos en común: alimentación, escolar, programa",
                "references": [],
                "embedding": [],
            },
        ]

        self.assertEqual(_document_relationships(documents), [])

    def test_same_specific_subject_still_creates_a_connection(self):
        documents = [
            {
                "id": "a",
                "subject": "Implementación del mapa interactivo de supervisión territorial",
                "central_topic": "",
                "references": [],
                "embedding": [],
            },
            {
                "id": "b",
                "subject": "Implementación del mapa interactivo de supervisión territorial",
                "central_topic": "",
                "references": [],
                "embedding": [],
            },
        ]

        relationships = _document_relationships(documents)

        self.assertEqual(len(relationships), 1)
        self.assertEqual(relationships[0]["reason"], "mismo asunto")

    def test_explicit_document_references_still_create_connections(self):
        documents = [
            {
                "id": "a",
                "document_number": "000161-2026-MIDIS/PAE-UA",
                "references": ["007737-2026-MIDIS/PAE-DE"],
                "embedding": [],
            },
            {
                "id": "b",
                "document_number": "007737-2026-MIDIS/PAE-DE",
                "references": [],
                "embedding": [],
            },
        ]

        relationships = _document_relationships(documents)

        self.assertEqual(len(relationships), 1)
        self.assertIn("referencia explícita", relationships[0]["reason"])


if __name__ == "__main__":
    unittest.main()
