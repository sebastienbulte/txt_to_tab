
import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(
    page_title="Concat txt → Excel",
    page_icon="📄",
    layout="wide"
)

st.title("📄 Fusion de fichiers .txt → Excel")

st.markdown("""
1. Uploade un ou plusieurs fichiers `.txt`  
2. Clique sur **Traiter**  
3. Je te montre le tableau et tu peux télécharger l'Excel
""")

# --- Formulaire upload ---
with st.form("upload_form"):
    uploaded_files = st.file_uploader(
        "Dépose ici tes fichiers .txt",
        type=["txt"],
        accept_multiple_files=True
    )

    submit_btn = st.form_submit_button("🚀 Traiter")

if submit_btn:
    if not uploaded_files:
        st.warning("⚠️ Merci d'uploader au moins un fichier .txt avant de lancer le traitement.")
    else:
        # On lit tous les fichiers et on construit la data
        rows = []
        for f in uploaded_files:
            try:
                content = f.read().decode("utf-8", errors="replace")
            except Exception:
                # fallback si encodage chelou
                content = f.read().decode("latin-1", errors="replace")

            rows.append({
                "url_fichier": f.name,
                "contenu": content
            })

        df = pd.DataFrame(rows)

        st.success("✅ Traitement terminé ! Voici l'aperçu du tableau :")
        st.dataframe(df, use_container_width=True)

        # --- Export Excel en mémoire ---
        def to_excel_bytes(dataframe: pd.DataFrame) -> BytesIO:
            output = BytesIO()
            with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                dataframe.to_excel(writer, index=False, sheet_name="txt_concat")
                for column_idx, col in enumerate(dataframe.columns):
                    series = dataframe[col].astype(str)
                    max_len = max([len(str(col))] + [len(v) for v in series])
                    max_len = min(max_len, 80)
                    worksheet = writer.sheets["txt_concat"]
                    worksheet.set_column(column_idx, column_idx, max_len + 2)
            output.seek(0)
            return output

        excel_bytes = to_excel_bytes(df)

        st.download_button(
            label="⬇️ Télécharger l'Excel",
            data=excel_bytes,
            file_name="resultat_txt.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
