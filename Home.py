import streamlit as st


# ==================================================
# Page setup
# ==================================================
st.set_page_config(
    page_title="Coordinator Dashboard",
    page_icon="📋",
    layout="wide",
)


# ==================================================
# Header
# ==================================================
st.title("📋 Coordinator Dashboard")
st.caption("v1.5.1 | Central hub for coordinator tools and production file lookup.")

st.divider()


# ==================================================
# Intro
# ==================================================
st.markdown(
    """
    Welcome to the **Coordinator Dashboard**.

    Use the tools in the sidebar to search for production documents, shot lists,
    delivery lists, and SKU references across the Stock Request folders.
    """
)


# ==================================================
# App cards
# ==================================================
col1, col2 = st.columns(2)

with col1:
    st.subheader("📁 Doc Finder")
    st.write(
        """
        Search Stock Request folders for shot lists and delivery lists using
        MSM project numbers, descriptions, file names, month folders, date folders,
        and project folder names.
        """
    )
    st.info("Use this when you need to find shot lists or delivery lists for a project.")

with col2:
    st.subheader("🔎 SKU Finder")
    st.write(
        """
        Search for a SKU across file names, folder paths, and Excel/CSV file contents.
        Useful when you need to find which list or project contains a specific SKU.
        """
    )
    st.info("Use this when you need to locate a product/SKU across lists.")


st.divider()


# ==================================================
# Helpful notes
# ==================================================
st.subheader("Recommended Workflow")

st.markdown(
    """
    1. Use **Doc Finder** when you know the MSM project number, project description, or date.
    2. Use **SKU Finder** when you only know the product SKU.
    3. Open the matching file or folder directly from the result table.
    4. Use the year/search scope controls in each app to search current or older folders.
    """
)

st.warning(
    "This dashboard depends on access to the M: drive. If results do not load, confirm the M: drive is connected."
)