import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Konwerter CSV do Excel", page_icon="📊")

st.title("📊 Konwerter plików CSV na Excel")
st.write("Wgraj swój plik CSV, a ja przygotuję dla Ciebie arkusz .xlsx")

# 1. Przesyłanie pliku
uploaded_file = st.file_uploader("Wybierz plik CSV", type=["csv"])

if uploaded_file is not None:
    try:
        # Odczyt danych (automatyczne wykrywanie separatora)
        # Większość polskich plików CSV używa średnika lub przecinka
        df = pd.read_csv(uploaded_file)
        
        st.success("Plik wczytany pomyślnie!")
        
        # Podgląd danych
        st.subheader("Podgląd danych:")
        st.dataframe(df.head(10))

        # 2. Konwersja do formatu Excel w pamięci (Buffer)
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Dane')
        
        processed_data = output.getvalue()

        # 3. Przycisk pobierania
        st.download_button(
            label="📥 Pobierz plik Excel (.xlsx)",
            data=processed_data,
            file_name="skonwertowany_arkusz.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Wystąpił błąd podczas przetwarzania: {e}")

else:
    st.info("Oczekiwanie na plik...")