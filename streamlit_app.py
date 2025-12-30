import streamlit as st
import yaml
from pathlib import Path
import shutil
import tempfile
import zipfile
from datetime import datetime
import io
import sys
import time

# Import from your new.py
from new import (
    _process_single_docx,
    _convert_doc_to_docx_if_needed,
    _lazy_imports
)

# Page config
st.set_page_config(
    page_title="Word-to-Excel Converter",
    page_icon="📄",
    layout="wide"
)

# Custom CSS
st.markdown("""
    <style>
    .main {
        padding: 2rem;
    }
    h1 {
        color: #1f77b4;
    }
    .stAlert {
        margin-top: 1rem;
    }
    </style>
""", unsafe_allow_html=True)

# ================================
# CONFIGURATION MANAGEMENT
# ================================

# Define paths
APP_DIR = Path(__file__).parent
DEFAULT_TEMPLATE_PATH = APP_DIR / "Template - UAT Plan V2.4.xlsx"
DEFAULT_CONFIG_PATH = APP_DIR / "mapping_requirements.yaml"

# Initialize session state
if 'config' not in st.session_state:
    # Load default config if exists
    if DEFAULT_CONFIG_PATH.exists():
        with open(DEFAULT_CONFIG_PATH, 'r') as f:
            st.session_state.config = yaml.safe_load(f)
    else:
        # Fallback default
        st.session_state.config = {
            'word_table_header_keywords': ["BR. No.", "Description", "Requirement"],
            'forward_fill_columns_in_word': ["BR. No.", "BR No", "BR No.", "BR.No."],
            'concat_separator': "\n\n",
            'excel_columns': [
                {'name': 'BR / FR #', 'from': ["BR. No.", "BR No", "BR No.", "BR.No.", "BR.  No."], 'type': 'text', 'required': True},
                {'name': 'Test Set / Description', 'from': 'Requirement', 'type': 'text'},
                {'name': 'Requirement', 'from': 'Description', 'type': 'text'},
                {'name': 'Notes', 'from': 'Notes', 'type': 'text', 'default': ''},
                {'name': 'Testing Status', 'from': 'Status', 'type': 'text', 'default': 'Not Started'}
            ]
        }

# Template management
if 'template_path' not in st.session_state:
    if DEFAULT_TEMPLATE_PATH.exists():
        st.session_state.template_path = DEFAULT_TEMPLATE_PATH
    else:
        st.session_state.template_path = None

# ================================
# HELPER FUNCTIONS
# ================================

def save_uploaded_file(uploaded_file, save_dir):
    """Save uploaded file to directory"""
    save_path = Path(save_dir) / uploaded_file.name
    with open(save_path, 'wb') as f:
        f.write(uploaded_file.getbuffer())
    return save_path

def create_results_zip(output_file, embedded_dir, images_dir):
    """Create a ZIP file with all results"""
    zip_buffer = io.BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        # Add Excel file
        if output_file.exists():
            zip_file.write(output_file, output_file.name)
        
        # Add embedded files
        if embedded_dir.exists():
            for file in embedded_dir.rglob('*'):
                if file.is_file():
                    arcname = f"embedded_files/{file.relative_to(embedded_dir)}"
                    zip_file.write(file, arcname)
        
        # Add images
        if images_dir.exists():
            for file in images_dir.rglob('*'):
                if file.is_file():
                    arcname = f"images/{file.relative_to(images_dir)}"
                    zip_file.write(file, arcname)
    
    zip_buffer.seek(0)
    return zip_buffer

def update_column_mapping(word_col, excel_col, config):
    """Update column mapping in config"""
    for col in config['excel_columns']:
        if col['name'] == excel_col:
            col['from'] = word_col
            break
    return config

# ================================
# SIDEBAR - Configuration
# ================================
with st.sidebar:
    st.title("Settings")
    
    # Template Management
    st.subheader("Excel Template")
    if st.session_state.template_path and st.session_state.template_path.exists():
        st.success(f"Using: {st.session_state.template_path.name}")
        
        # Option to update template
        with st.expander("Update Template"):
            new_template = st.file_uploader(
                "Upload new template",
                type=['xlsx'],
                key='new_template'
            )
            if new_template and st.button("Save as Default Template"):
                with open(DEFAULT_TEMPLATE_PATH, 'wb') as f:
                    f.write(new_template.getbuffer())
                st.session_state.template_path = DEFAULT_TEMPLATE_PATH
                st.success("Template updated!")
                st.rerun()
    else:
        st.warning("No default template")
        upload_template = st.file_uploader(
            "Upload template to set as default",
            type=['xlsx'],
            key='initial_template'
        )
        if upload_template and st.button("Set as Default"):
            with open(DEFAULT_TEMPLATE_PATH, 'wb') as f:
                f.write(upload_template.getbuffer())
            st.session_state.template_path = DEFAULT_TEMPLATE_PATH
            st.success("Template saved!")
            st.rerun()
    
    st.markdown("---")
    
    # Column Mapping UI - BA Friendly!
    st.subheader("Column Mapping")
    st.caption("Map Word columns to Excel columns")
    
    with st.expander("Configure Mapping", expanded=False):
        st.markdown("**Excel: Test Set / Description**")
        test_desc_mapping = st.selectbox(
            "Maps from Word column:",
            ["Requirement", "Description", "Test Set", "Custom"],
            index=0 if st.session_state.config['excel_columns'][1]['from'] == 'Requirement' else 1,
            key='test_desc_map'
        )
        
        st.markdown("**Excel: Requirement**")
        req_mapping = st.selectbox(
            "Maps from Word column:",
            ["Description", "Requirement", "Details", "Custom"],
            index=0 if st.session_state.config['excel_columns'][2]['from'] == 'Description' else 1,
            key='req_map'
        )
        
        if st.button("Apply Mapping Changes"):
            # Update config
            st.session_state.config['excel_columns'][1]['from'] = test_desc_mapping
            st.session_state.config['excel_columns'][2]['from'] = req_mapping
            st.success("Mapping updated!")
    
    # Show current mapping summary
    st.info(f"""
    **Current Mapping:**
    - Test Set/Desc ← {st.session_state.config['excel_columns'][1]['from']}
    - Requirement ← {st.session_state.config['excel_columns'][2]['from']}
    """)
    
    st.markdown("---")
    
    # Processing options
    st.subheader("Processing Options")
    convert_doc = st.checkbox("Convert .doc files", value=True)
    replace_data = st.checkbox("Replace existing data", value=True)
    verbose = st.checkbox("Verbose logging", value=False)
    
    # Sheet name
    sheet_name = st.text_input("Sheet name", value="Requirements")
    
    st.markdown("---")
    
    # Advanced config
    with st.expander("Advanced Configuration"):
        config_file = st.file_uploader(
            "Upload YAML config",
            type=['yaml', 'yml']
        )
        if config_file:
            try:
                loaded_config = yaml.safe_load(config_file)
                st.session_state.config = loaded_config
                st.success("Config loaded!")
            except Exception as e:
                st.error(f"Error: {e}")
        
        # Download current config
        config_yaml = yaml.dump(st.session_state.config, default_flow_style=False)
        st.download_button(
            label="Download Configuration",
            data=config_yaml,
            file_name=f"config_{datetime.now().strftime('%Y%m%d')}.yaml",
            mime="text/yaml"
        )

# ================================
# MAIN CONTENT
# ================================
st.title("Word-to-Excel Converter")
st.markdown("**Convert Business Requirement documents to Excel with images and embedded files**")
st.markdown("---")

# Create tabs
tab1, tab2, tab3 = st.tabs(["Upload & Process", "Results", "Help"])

# ================================
# TAB 1: Upload & Process
# ================================
with tab1:
    st.subheader("Step 1: Upload Word Documents")
    
    word_files = st.file_uploader(
        "Select Word files (.docx or .doc)",
        type=['docx', 'doc'],
        accept_multiple_files=True,
        help="Upload one or more Word documents"
    )
    
    if word_files:
        st.success(f"{len(word_files)} file(s) selected")
        with st.expander("View files"):
            for file in word_files:
                file_size = len(file.getvalue()) / 1024
                st.text(f"{file.name} ({file_size:.1f} KB)")
    
    st.markdown("---")
    
    # Check if template exists
    if not st.session_state.template_path or not st.session_state.template_path.exists():
        st.error("Please set a default template in the sidebar first!")
        st.stop()
    
    # Process button
    process_btn = st.button(
        "Process Documents",
        type="primary",
        disabled=not word_files,
        use_container_width=True
    )
    
    # Processing logic
    if process_btn:
        # Create a PERSISTENT output directory (not temp!)
        output_base = APP_DIR / "output"
        output_base.mkdir(exist_ok=True)
        
        run_id = datetime.now().strftime('%Y%m%d_%H%M%S')
        run_dir = output_base / f"run_{run_id}"
        run_dir.mkdir()
        
        input_dir = run_dir / "input"
        results_dir = run_dir / "results"
        input_dir.mkdir()
        results_dir.mkdir()
        
        try:
            # Progress tracking
            progress_bar = st.progress(0)
            status_container = st.empty()
            log_container = st.expander("Processing Log", expanded=True)
            
            with log_container:
                st.text("Starting processing...")
            
            # Save configuration
            config_path = run_dir / "mapping.yaml"
            with open(config_path, 'w') as f:
                yaml.dump(st.session_state.config, f)
            progress_bar.progress(0.1)
            
            # Copy template
            with log_container:
                st.text(f"Using template: {st.session_state.template_path.name}")
            template_copy = results_dir / st.session_state.template_path.name
            shutil.copy2(st.session_state.template_path, template_copy)
            progress_bar.progress(0.2)
            
            # Save Word files
            saved_word_files = []
            for i, word_file in enumerate(word_files):
                with log_container:
                    st.text(f"Uploading: {word_file.name}")
                file_path = save_uploaded_file(word_file, input_dir)
                saved_word_files.append(file_path)
                progress_bar.progress(0.2 + (0.2 * (i + 1) / len(word_files)))
            
            # Create output Excel file
            output_file = results_dir / f"output_{run_id}.xlsx"
            shutil.copy2(template_copy, output_file)
            
            with log_container:
                st.text("=" * 50)
                st.text("Processing documents...")
                st.text("=" * 50)
            
            # Process each Word file
            total_rows = 0
            for i, doc_file in enumerate(saved_word_files):
                base_progress = 0.4 + (0.5 * i / len(saved_word_files))
                
                with log_container:
                    st.text(f"\nProcessing: {doc_file.name}")
                
                status_container.info(f"Processing {i+1}/{len(saved_word_files)}: {doc_file.name}")
                
                # Convert .doc if needed
                if convert_doc and doc_file.suffix.lower() == '.doc':
                    with log_container:
                        st.text("   Converting .doc to .docx...")
                    converted_dir = run_dir / "converted"
                    converted_dir.mkdir(exist_ok=True)
                    doc_file = _convert_doc_to_docx_if_needed(doc_file, True, converted_dir)
                
                if doc_file.suffix.lower() == '.doc':
                    with log_container:
                        st.text(f"   Warning: Could not convert, skipping...")
                    continue
                
                # Process the document
                try:
                    with log_container:
                        st.text(f"   Extracting tables and images...")
                    
                    rows = _process_single_docx(
                        doc_file,
                        output_file,
                        sheet_name,
                        config_path,
                        output_file,
                        replace=(replace_data and i == 0),
                        verbose=verbose
                    )
                    
                    total_rows += rows
                    
                    with log_container:
                        st.text(f"   Success: {rows} rows processed")
                    
                except Exception as e:
                    with log_container:
                        st.text(f"   Error: {str(e)[:100]}")
                    if verbose:
                        with log_container:
                            st.exception(e)
                
                progress_bar.progress(base_progress + (0.5 / len(saved_word_files)))
            
            progress_bar.progress(1.0)
            status_container.empty()
            
            with log_container:
                st.text("=" * 50)
                st.text("Processing complete!")
                st.text(f"   Total rows: {total_rows}")
                st.text("=" * 50)
            
            # Give Windows a moment to release file handles
            time.sleep(1)
            
            # Read results (IMPORTANT: Do this BEFORE any cleanup)
            with open(output_file, 'rb') as f:
                excel_bytes = f.read()
            
            embedded_dir = results_dir / "embedded_files"
            images_dir = results_dir / "images"
            
            with log_container:
                st.text("\nCreating download package...")
            
            # Create ZIP
            zip_buffer = create_results_zip(output_file, embedded_dir, images_dir)
            
            # Store in session state
            st.session_state['results'] = {
                'excel_file': excel_bytes,
                'excel_name': output_file.name,
                'zip_file': zip_buffer.getvalue(),
                'total_rows': total_rows,
                'timestamp': datetime.now(),
                'files_processed': len(saved_word_files)
            }
            
            st.balloons()
            st.success(f"Success! Processed {total_rows} rows from {len(saved_word_files)} document(s)")
            st.info("Go to the Results tab to download your files")
            
        except Exception as e:
            st.error(f"Fatal Error: {str(e)}")
            if verbose:
                st.exception(e)

# ================================
# TAB 2: Results
# ================================
with tab2:
    st.header("Results")
    
    if 'results' in st.session_state:
        results = st.session_state['results']
        
        # Summary metrics
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Files Processed", results['files_processed'])
        with col2:
            st.metric("Rows Extracted", results['total_rows'])
        with col3:
            st.metric("Completed", results['timestamp'].strftime('%H:%M:%S'))
        
        st.markdown("---")
        
        # Download buttons
        st.subheader("Downloads")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.download_button(
                label="Download Excel File",
                data=results['excel_file'],
                file_name=results['excel_name'],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary"
            )
            st.caption("Excel file with formatted data")
        
        with col2:
            st.download_button(
                label="Download Complete Package (ZIP)",
                data=results['zip_file'],
                file_name=f"complete_results_{results['timestamp'].strftime('%Y%m%d_%H%M%S')}.zip",
                mime="application/zip",
                use_container_width=True
            )
            st.caption("ZIP includes Excel + images + embedded files")
        
        st.info("Note: The ZIP package contains everything - Excel file, extracted images, and embedded PDFs/Excel files")
        
    else:
        st.info("No results yet. Process some documents in the Upload & Process tab.")

# ================================
# TAB 3: Help
# ================================
with tab3:
    st.header("Help & Documentation")
    
    st.subheader("Quick Start Guide")
    st.write("1. Upload your Word documents (.docx or .doc)")
    st.write("2. Default template is already loaded")
    st.write("3. Adjust column mapping if needed (in sidebar)")
    st.write("4. Click 'Process Documents'")
    st.write("5. Download results from the Results tab")
    
    st.markdown("---")
    
    st.subheader("Column Mapping")
    st.write("Use the sidebar to configure how Word columns map to Excel:")
    st.code("""
Example 1 (Default):
  Word "Requirement" → Excel "Test Set / Description"
  Word "Description" → Excel "Requirement"

Example 2 (Direct mapping):
  Word "Requirement" → Excel "Requirement"
  Word "Description" → Excel "Test Set / Description"
    """)
    
    st.markdown("---")
    
    st.subheader("Template Management")
    st.write("- Default template is loaded automatically")
    st.write("- To update: Use 'Update Template' in sidebar")
    st.write("- New template will be used for all future conversions")
    
    st.markdown("---")
    
    st.subheader("Troubleshooting")
    st.write("**No tables found:** Check headers match BR. No., Description, Requirement")
    st.write("**.doc conversion fails:** Ensure Microsoft Word is installed")
    st.write("**File locked error:** Close any open Excel files before processing")
    
    with st.expander("View Current Configuration"):
        st.code(yaml.dump(st.session_state.config, default_flow_style=False), language='yaml')

# Footer
st.markdown("---")
st.caption("Plymouth Rock Assurance Corporation | Word-to-Excel Automation Tool")