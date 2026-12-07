# -*- coding: utf-8 -*-
"""
Panel interactivo de Vista Previa y Edición de Excel + Selección y Vista Previa de Archivos
para WL Hopper y WL Hopper 3.0.
"""
import os
import base64
import pandas as pd
import streamlit as st


def _render_pdf_preview(file_path: str):
    """Renderiza la primera(s) página(s) de un PDF como imagen (PyMuPDF) o visor embebido."""
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(file_path)
        total_pages = len(doc)
        if total_pages == 0:
            st.warning("El PDF no contiene páginas visibles.")
            doc.close()
            return
        max_show = min(total_pages, 3)
        if total_pages > 1:
            page_num = st.number_input(
                f"Página a visualizar (total: {total_pages}):",
                min_value=1,
                max_value=total_pages,
                value=1,
                step=1,
                key=f"pdf_pg_{os.path.basename(file_path)}"
            )
            pix = doc[int(page_num) - 1].get_pixmap(dpi=130)
            st.image(pix.tobytes("png"), use_container_width=True, caption=f"{os.path.basename(file_path)} — Pág. {int(page_num)}/{total_pages}")
        else:
            pix = doc[0].get_pixmap(dpi=130)
            st.image(pix.tobytes("png"), use_container_width=True, caption=os.path.basename(file_path))
        doc.close()
        return
    except Exception:
        pass

    # Fallback: visor PDF embebido base64
    try:
        with open(file_path, "rb") as f:
            b64_pdf = base64.b64encode(f.read()).decode("utf-8")
        st.markdown(
            f'<iframe src="data:application/pdf;base64,{b64_pdf}" width="100%" height="520" style="border:1px solid #cbd5e1;border-radius:8px;"></iframe>',
            unsafe_allow_html=True,
        )
    except Exception as e:
        st.warning(f"No se pudo generar la vista previa del PDF: {e}")


def render_preview_and_selection_panel(df_excel: pd.DataFrame, temp_dir: str = "descargas_temp"):
    """
    Muestra:
      1) Vista previa editable del Excel con alta/baja de columnas.
      2) Resumen de archivos descargados con checkboxes para incluir/excluir del ZIP
         y vista previa inline de PDFs/imágenes.
    Devuelve: (df_final_para_excel, lista_rutas_seleccionadas_para_zip)
    """
    st.markdown("### 📋 Vista Previa y Edición antes de Descargar")
    tab_ex, tab_files = st.tabs(["📊 Vista Previa y Editor de Excel", "📂 Resumen y Vista Previa de Archivos"])

    # ------------------------------------------------------------------
    # TAB 1: EXCEL PREVIEW & EDITOR
    # ------------------------------------------------------------------
    df_final = df_excel.copy() if df_excel is not None else pd.DataFrame()
    with tab_ex:
        if df_final.empty:
            st.info("No hay filas para mostrar en la vista previa del Excel.")
        else:
            # Inicializar estado de columnas extra y columnas activas si cambió el dataframe base
            df_sig = f"{len(df_final)}_{list(df_final.columns)}"
            if st.session_state.get("_wl_preview_sig") != df_sig:
                st.session_state["_wl_preview_sig"] = df_sig
                st.session_state["_wl_work_df"] = df_final.copy()
                st.session_state["_wl_active_cols"] = list(df_final.columns)

            work_df = st.session_state.get("_wl_work_df", df_final).copy()
            all_cols = list(work_df.columns)
            active_cols = [c for c in st.session_state.get("_wl_active_cols", all_cols) if c in all_cols]
            if not active_cols:
                active_cols = list(all_cols)

            c_cols, c_add1, c_add2, c_add3 = st.columns([2.6, 1.3, 1.1, 0.9])
            with c_cols:
                chosen_cols = st.multiselect(
                    "Columnas a incluir en el Excel:",
                    options=all_cols,
                    default=active_cols,
                    key="wl_excel_cols_multiselect"
                )
                if chosen_cols:
                    st.session_state["_wl_active_cols"] = chosen_cols
                else:
                    chosen_cols = all_cols
            with c_add1:
                new_col_name = st.text_input("Nueva columna:", placeholder="Ej: COMENTARIO", key="wl_new_col_name")
            with c_add2:
                new_col_val = st.text_input("Valor inicial:", placeholder="Opcional", key="wl_new_col_val")
            with c_add3:
                st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                if st.button("➕ Agregar", key="wl_btn_add_col", use_container_width=True):
                    cn = (new_col_name or "").strip().upper()
                    if cn and cn not in work_df.columns:
                        work_df[cn] = new_col_val
                        st.session_state["_wl_work_df"] = work_df
                        st.session_state["_wl_active_cols"] = chosen_cols + [cn]
                        st.rerun()

            edited_df = st.data_editor(
                work_df[chosen_cols],
                num_rows="dynamic",
                use_container_width=True,
                key="wl_excel_data_editor"
            )
            # Sincronizar cambios sobre work_df preservando columnas ocultas si existieran
            df_final = edited_df.copy()
            st.caption(f"✅ El archivo Excel que descargues incluirá **{len(df_final)} fila(s)** y **{len(df_final.columns)} columna(s)** exactamente como se ven arriba.")

    # ------------------------------------------------------------------
    # TAB 2: RESUMEN, CHECKLIST Y VISTA PREVIA DE ARCHIVOS
    # ------------------------------------------------------------------
    selected_paths = []
    with tab_files:
        found_files = []
        if os.path.isdir(temp_dir):
            for root, _, files in os.walk(temp_dir):
                for fname in sorted(files):
                    fpath = os.path.join(root, fname)
                    if os.path.isfile(fpath):
                        size_kb = round(os.path.getsize(fpath) / 1024.0, 1)
                        ext = os.path.splitext(fname)[1].lower().lstrip(".") or "archivo"
                        found_files.append({
                            "path": fpath,
                            "name": fname,
                            "ext": ext.upper(),
                            "size_kb": size_kb,
                        })

        if not found_files:
            st.info("No hay archivos descargados en esta corrida para incluir en el ZIP.")
        else:
            total_kb = sum(x["size_kb"] for x in found_files)
            st.caption(f"📦 Se encontraron **{len(found_files)} archivo(s)** ({total_kb/1024.0:.2f} MB total). Tildá o destildá los que quieras incluir en el ZIP:")

            # Inicializar selección por defecto (todos tildados)
            files_sig = tuple(x["name"] for x in found_files)
            if st.session_state.get("_wl_files_sig") != files_sig:
                st.session_state["_wl_files_sig"] = files_sig
                st.session_state["_wl_files_checked"] = {x["name"]: True for x in found_files}

            c_all1, c_all2, _ = st.columns([1, 1, 3])
            with c_all1:
                if st.button("☑️ Tildar todos", key="wl_chk_all", use_container_width=True):
                    st.session_state["_wl_files_checked"] = {x["name"]: True for x in found_files}
                    st.rerun()
            with c_all2:
                if st.button("⬜ Destildar todos", key="wl_unchk_all", use_container_width=True):
                    st.session_state["_wl_files_checked"] = {x["name"]: False for x in found_files}
                    st.rerun()

            checked_map = st.session_state.get("_wl_files_checked", {})
            df_files = pd.DataFrame([
                {
                    "Incluir": bool(checked_map.get(x["name"], True)),
                    "Archivo": x["name"],
                    "Tipo": x["ext"],
                    "Tamaño (KB)": x["size_kb"],
                }
                for x in found_files
            ])

            edited_files = st.data_editor(
                df_files,
                hide_index=True,
                use_container_width=True,
                disabled=["Archivo", "Tipo", "Tamaño (KB)"],
                column_config={
                    "Incluir": st.column_config.CheckboxColumn("Incluir en ZIP", default=True),
                },
                key="wl_files_selector_editor"
            )

            name_to_path = {x["name"]: x["path"] for x in found_files}
            new_checked = {}
            for _, row_f in edited_files.iterrows():
                inc = bool(row_f["Incluir"])
                nm = str(row_f["Archivo"])
                new_checked[nm] = inc
                if inc and nm in name_to_path:
                    selected_paths.append(name_to_path[nm])
            st.session_state["_wl_files_checked"] = new_checked

            st.caption(f"🎯 Archivos seleccionados para el ZIP: **{len(selected_paths)} / {len(found_files)}**")

            # --- VISTA PREVIA DEL ARCHIVO SELECCIONADO ---
            st.markdown("---")
            st.markdown("#### 👁️ Vista Previa de Archivo")
            col_pv1, col_pv2 = st.columns([3, 1])
            with col_pv1:
                preview_name = st.selectbox(
                    "Elegí un archivo para corroborar antes de descargar:",
                    options=[x["name"] for x in found_files],
                    key="wl_file_preview_select"
                )
            pv_path = name_to_path.get(preview_name)
            with col_pv2:
                st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                if pv_path and os.path.isfile(pv_path):
                    with open(pv_path, "rb") as _fp_ind:
                        st.download_button(
                            "⬇️ Bajar solo este",
                            data=_fp_ind.read(),
                            file_name=preview_name,
                            use_container_width=True,
                            key=f"wl_dl_single_{preview_name}"
                        )

            if pv_path and os.path.isfile(pv_path):
                ext_low = os.path.splitext(pv_path)[1].lower()
                if ext_low == ".pdf":
                    _render_pdf_preview(pv_path)
                elif ext_low in (".png", ".jpg", ".jpeg", ".webp"):
                    st.image(pv_path, use_container_width=True, caption=preview_name)
                else:
                    st.info(f"Archivo `{preview_name}` listo para descarga (vista previa directa disponible para PDF e imágenes).")

    return df_final, selected_paths
