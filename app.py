from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter

import openpyxl
import streamlit as st

from wacc_agent.agent import WaccAgent

ROOT = Path(__file__).resolve().parent
MAP = ROOT / "config" / "mapping.yaml"
LOGO = ROOT / "assets" / "pwc_logo.png"


def format_generation_time(elapsed_seconds: float) -> str:
    minutes, seconds = divmod(elapsed_seconds, 60)
    if minutes:
        return f"{int(minutes)} min {seconds:04.1f} s".replace(".", ",")
    return f"{seconds:.1f} s".replace(".", ",")


st.set_page_config(
    page_title="Agente WACC",
    page_icon=":material/description:",
    layout="wide",
)

st.html(
    """
    <style>
    .st-key-page_content {
        background-color: #FFFFFF;
        max-width: 1180px;
        margin: 0 auto;
        padding: 1rem;
        border-radius: 6px;
    }
    .st-key-brand_header {
        background-color: #FFFFFF;
        border-bottom: 1px solid #D8D2CA;
        margin-bottom: 1.15rem;
        padding-bottom: 0.4rem;
    }
    .st-key-workspace_panel {
        background-color: #FAF7F1;
        border-radius: 6px;
        padding: 1rem 1.25rem;
    }
    .st-key-brand_label {
        border-left: 1px solid #D8D2CA;
        padding-left: 1rem;
    }
    .st-key-generation_timer {
        background-color: #FFFFFF;
        box-sizing: border-box;
        border-radius: 999px;
        color: #000000;
        min-width: 250px;
        padding: 0.3rem 0.75rem;
        text-align: center;
        width: fit-content;
    }
    .st-key-generation_timer p {
        color: #000000;
        font-weight: 600;
        margin: 0;
        text-align: center;
        white-space: nowrap;
    }
    .st-key-source_card,
    .st-key-review_card {
        background-color: #FFFFFF;
    }
    .st-key-source_card h3::before,
    .st-key-review_card h3::before {
        background: #D35400;
        content: "";
        display: inline-block;
        height: 1.15em;
        margin-right: 0.55rem;
        vertical-align: -0.15em;
        width: 4px;
    }
    .st-key-review_notice {
        background: #FFF1D9;
        border-left: 4px solid #E8A23A;
        border-radius: 4px;
        box-sizing: border-box;
        display: flex;
        align-items: center;
        min-height: 2.55rem;
        padding: 0.6rem 0.9rem;
    }
    .st-key-review_notice p {
        margin: 0;
    }
    .st-key-generate_wacc button {
        font-weight: 700;
        min-height: 2.55rem;
    }
    </style>
    """
)

with st.container(key="page_content"):
    with st.container(
        key="brand_header",
        horizontal=True,
        vertical_alignment="center",
        wrap=False,
    ):
        with st.container(
            horizontal=True,
            vertical_alignment="center",
            wrap=False,
        ):
            if LOGO.is_file():
                st.image(str(LOGO), width=72, alt="Logo")

            with st.container(
                key="brand_label",
                vertical_alignment="center"
            ):
                st.markdown("**AGENTE WACC**")

            st.space("stretch")

            with st.container(
                key="generation_timer",
                horizontal=True,
                vertical_alignment="center",
            ):
                generation_timer = st.empty()

    last_generation_time = st.session_state.get("generation_elapsed_seconds")
    if last_generation_time is None:
        generation_timer.markdown(
            ":material/timer: **Tiempo de generación · —**",
            width="stretch",
        )
    else:
        generation_timer.markdown(
            f":material/timer: **Tiempo de generación · {format_generation_time(last_generation_time)}**",
            width="stretch",
        )

    with st.container(key="workspace_panel"):
        st.title("Agente de informes WACC")
        st.write("Usa el Excel como fuente de datos y la plantilla Word como referencia de formato.")

        with st.form("wacc_report_form", border=False):
            source_col, review_col = st.columns(2, gap="large", vertical_alignment="top")

            with source_col:
                with st.container(key="source_card", border=True, height="stretch"):
                    st.subheader("Documentos de origen")
                    excel_file = st.file_uploader(
                        "Excel WACC",
                        type=["xlsx", "xlsm"],
                        key="excel_file",
                    )
                    template_file = st.file_uploader(
                        "Plantilla Word maestra",
                        type=["docx"],
                        key="template_file",
                    )

            with review_col:
                with st.container(key="review_card", border=True, height="stretch"):
                    st.subheader("Datos de revisión")
                    sector = st.text_input("Sector verificado", key="sector")
                    legal_name = st.text_input(
                        "Razón social validada (opcional)",
                        key="legal_name",
                    )
                    review_date = st.date_input(
                        "Fecha de revisión",
                        value=date.today(),
                        format="DD/MM/YYYY",
                        key="review_date",
                    )
                    import sys

                    visual_update = st.checkbox(
                        "Actualizar las seis tablas e imágenes con Microsoft Office",
                        value=False,
                        disabled=sys.platform != "win32",
                        help="Esta funcionalidad requiere Microsoft Office instalado en Windows."
                    )
                    )

            notice_col, button_col = st.columns(
                [2.7, 1],
                vertical_alignment="center",
            )
            with notice_col:
                with st.container(key="review_notice"):
                    st.markdown("El borrador requiere revisión humana y visual.")
            with button_col:
                submitted = st.form_submit_button(
                    "Generar borrador WACC",
                    type="primary",
                    width="stretch",
                    key="generate_wacc",
                )

        if submitted:
            sector_value = sector.strip()
            if not excel_file or not template_file:
                st.session_state["generation_elapsed_seconds"] = None
                generation_timer.markdown(
                    ":material/timer: **Tiempo de generación · —**",
                    width="stretch",
                )
                st.error("Carga el Excel WACC y la plantilla Word maestra.")
                st.stop()
            if not sector_value:
                st.session_state["generation_elapsed_seconds"] = None
                generation_timer.markdown(
                    ":material/timer: **Tiempo de generación · —**",
                    width="stretch",
                )
                st.error("Introduce el sector verificado.")
                st.stop()

            generation_timer.markdown(
                ":material/timer: **Generando informe…**",
                width="stretch",
            )
            generation_started_at = perf_counter()
            elapsed_seconds = None

            with st.spinner("Generando borrador WACC..."):
                try:
                    with TemporaryDirectory() as temporary_directory:
                        work = Path(temporary_directory)
                        excel_path = work / ("entrada" + Path(excel_file.name).suffix.lower())
                        template_path = work / "plantilla.docx"
                        excel_path.write_bytes(excel_file.getvalue())
                        template_path.write_bytes(template_file.getvalue())

                        workbook = openpyxl.load_workbook(
                            excel_path,
                            read_only=True,
                            data_only=True,
                            keep_vba=excel_path.suffix.lower() == ".xlsm",
                        )
                        st.info("Pestañas: " + ", ".join(workbook.sheetnames))
                        workbook.close()

                        result = WaccAgent(MAP).run(
                            excel_path,
                            template_path,
                            work / "output",
                            sector_value,
                            legal_name,
                            review_date.strftime("%d/%m/%Y"),
                            visuals,
                        )

                        for issue in result.issues:
                            show_issue = st.error if issue.severity == "BLOCKER" else st.warning
                            show_issue(f"{issue.code}: {issue.message}")

                        document = (
                            result.docx.read_bytes()
                            if result.docx and result.docx.exists()
                            else None
                        )
                        document_name = result.docx.name if result.docx else "Informe_WACC.docx"
                        trace = result.trace.read_bytes()

                        if document and not result.blocked:
                            st.success("Borrador generado.")
                            st.download_button(
                                "Descargar Word",
                                document,
                                document_name,
                                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                width="stretch",
                            )
                        st.download_button(
                            "Descargar trazabilidad JSON",
                            trace,
                            result.trace.name,
                            "application/json",
                        )
                except Exception as exc:
                    st.exception(exc)
                finally:
                    if elapsed_seconds is None:
                        elapsed_seconds = perf_counter() - generation_started_at
                    st.session_state["generation_elapsed_seconds"] = elapsed_seconds
                    timer_label = (
                        f"Tiempo de generación · {format_generation_time(elapsed_seconds)}"
                    )
                    generation_timer.markdown(
                        f":material/timer: **{timer_label}**",
                        width="stretch",
                    )
