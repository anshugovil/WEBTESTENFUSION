"""
Enhanced Unified Trade Processing Pipeline - WEB DEPLOYMENT VERSION
Optimized for Streamlit Cloud deployment via GitHub
"""

import streamlit as st
import pandas as pd
from pathlib import Path
import tempfile
import logging
from datetime import datetime
import traceback
import os
import sys
import io
import base64

# Configure for web deployment
IS_CLOUD = os.environ.get('STREAMLIT_SHARING_MODE') or not Path('/tmp').exists()

# Import existing modules - Add current directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    from input_parser import InputParser
    from Trade_Parser import TradeParser  
    from position_manager import PositionManager
    from trade_processor import TradeProcessor
    from output_generator import OutputGenerator
    from acm_mapper import ACMMapper
    
    # Import enhanced modules with error handling
    try:
        from deliverables_calculator import DeliverableCalculator
        from enhanced_recon_module import EnhancedReconciliation
        NEW_FEATURES_AVAILABLE = True
    except ImportError as e:
        st.warning(f"Some features unavailable: {e}")
        NEW_FEATURES_AVAILABLE = False
    
    try:
        from expiry_delivery_module import ExpiryDeliveryGenerator
        EXPIRY_DELIVERY_AVAILABLE = True
    except ImportError:
        EXPIRY_DELIVERY_AVAILABLE = False
        
except ModuleNotFoundError as e:
    st.error(f"Failed to import modules: {e}")
    st.error("Please ensure all module files are in the same directory as this app")
    st.stop()

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Page config
st.set_page_config(
    page_title="Trade Processing Pipeline",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS (simplified for web)
st.markdown("""
    <style>
    .main { padding: 0rem 1rem; }
    h1 { color: #1f77b4; }
    .stDownloadButton button { 
        width: 100%; 
        background-color: #4CAF50; 
        color: white; 
    }
    </style>
    """, unsafe_allow_html=True)

# Web-safe directory handling
def get_temp_dir():
    """Get temporary directory that works in cloud deployment"""
    if IS_CLOUD:
        # Use streamlit's temp directory in cloud
        return Path(tempfile.gettempdir())
    else:
        # Local development
        temp_dir = Path("temp")
        temp_dir.mkdir(exist_ok=True)
        return temp_dir

def ensure_directories():
    """Ensure required directories exist (for local dev only)"""
    if not IS_CLOUD:
        dirs = ["output", "output/stage1", "output/stage2", "output/expiry_deliveries", "temp"]
        for dir_path in dirs:
            Path(dir_path).mkdir(parents=True, exist_ok=True)
    # In cloud, we'll use in-memory operations

ensure_directories()

# Helper function to create downloadable files
def create_download_button(data, filename, label, mime_type="text/csv"):
    """Create download button for data"""
    if isinstance(data, pd.DataFrame):
        csv = data.to_csv(index=False)
        b64 = base64.b64encode(csv.encode()).decode()
        href = f'<a href="data:file/csv;base64,{b64}" download="{filename}">{label}</a>'
        st.markdown(href, unsafe_allow_html=True)
        return csv.encode()
    elif isinstance(data, bytes):
        return data
    else:
        return str(data).encode()

def save_file_web_safe(content, filename, file_type="csv"):
    """Save file in a web-safe manner"""
    if IS_CLOUD:
        # In cloud, return content as bytes for download
        if isinstance(content, pd.DataFrame):
            if file_type == "csv":
                return content.to_csv(index=False).encode()
            elif file_type == "xlsx":
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    content.to_excel(writer, index=False)
                return buffer.getvalue()
        return content
    else:
        # Local development - save to file
        output_dir = Path("output")
        output_dir.mkdir(exist_ok=True)
        filepath = output_dir / filename
        
        if isinstance(content, pd.DataFrame):
            if file_type == "csv":
                content.to_csv(filepath, index=False)
            elif file_type == "xlsx":
                content.to_excel(filepath, index=False)
        elif isinstance(content, bytes):
            with open(filepath, 'wb') as f:
                f.write(content)
        else:
            with open(filepath, 'w') as f:
                f.write(str(content))
        
        return filepath

def main():
    st.title("📊 Trade Processing Pipeline - Web Edition")
    st.markdown("### Comprehensive trade processing system optimized for web deployment")
    
    # Initialize session state
    if 'stage1_complete' not in st.session_state:
        st.session_state.stage1_complete = False
    if 'stage2_complete' not in st.session_state:
        st.session_state.stage2_complete = False
    if 'stage1_outputs' not in st.session_state:
        st.session_state.stage1_outputs = {}
    if 'stage2_outputs' not in st.session_state:
        st.session_state.stage2_outputs = {}
    if 'dataframes' not in st.session_state:
        st.session_state.dataframes = {}
    
    # Sidebar
    with st.sidebar:
        st.header("📂 Input Files")
        
        # Stage 1 Section
        st.markdown("### Stage 1: Strategy Processing")
        
        position_file = st.file_uploader(
            "1. Position File",
            type=['xlsx', 'xls', 'csv'],
            key='position_file',
            help="BOD, Contract, or MS format"
        )
        
        trade_file = st.file_uploader(
            "2. Trade File", 
            type=['xlsx', 'xls', 'csv'],
            key='trade_file',
            help="MS format trade file"
        )
        
        # Mapping file - simplified for web
        st.subheader("3. Mapping File")
        mapping_file = st.file_uploader(
            "Upload Mapping File (CSV)",
            type=['csv'],
            key='mapping_file',
            help="CSV file with symbol-to-ticker mappings"
        )
        
        # Check if default mapping exists in repo
        default_mapping_path = "futures mapping.csv"
        use_default_mapping = False
        
        if Path(default_mapping_path).exists():
            use_default = st.checkbox(f"Use default mapping from repository", value=True)
            if use_default:
                use_default_mapping = True
                mapping_file = None
                st.success(f"✓ Using default mapping")
        
        st.divider()
        
        # Stage 2 Section
        st.markdown("### Stage 2: ACM Mapping")
        use_default_schema = st.checkbox("Use built-in ACM schema", value=True)
        
        custom_schema_file = None
        if not use_default_schema:
            custom_schema_file = st.file_uploader(
                "Upload ACM Schema",
                type=['xlsx', 'xls'],
                key='custom_schema_file'
            )
        
        st.divider()
        
        # Process buttons
        can_process_stage1 = (
            position_file is not None and 
            trade_file is not None and 
            (mapping_file is not None or use_default_mapping)
        )
        
        can_process_stage2 = st.session_state.stage1_complete
        
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("🚀 Run Stage 1", type="primary", use_container_width=True, disabled=not can_process_stage1):
                process_stage1_web(position_file, trade_file, mapping_file, use_default_mapping)
        
        with col2:
            if st.button("🎯 Run Stage 2", type="secondary", use_container_width=True, disabled=not can_process_stage2):
                process_stage2_web(use_default_schema, custom_schema_file)
        
        # Complete pipeline button
        if can_process_stage1:
            st.divider()
            if st.button("⚡ Run Complete Pipeline", type="primary", use_container_width=True):
                if process_stage1_web(position_file, trade_file, mapping_file, use_default_mapping):
                    process_stage2_web(use_default_schema, custom_schema_file)
                    st.success("✅ Pipeline complete!")
                    st.balloons()
        
        st.divider()
        if st.button("🔄 Reset All", type="secondary", use_container_width=True):
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()
    
    # Main content tabs
    tabs = st.tabs(["📊 Overview", "📄 Stage 1", "📋 Stage 2", "📥 Downloads"])
    
    with tabs[0]:
        display_pipeline_overview()
    
    with tabs[1]:
        display_stage1_results()
    
    with tabs[2]:
        display_stage2_results()
    
    with tabs[3]:
        display_downloads_web()

def process_stage1_web(position_file, trade_file, mapping_file, use_default_mapping):
    """Process Stage 1 with web-safe file handling"""
    try:
        with st.spinner("Processing Stage 1..."):
            temp_dir = get_temp_dir()
            
            # Save uploaded files to temp
            with tempfile.NamedTemporaryFile(delete=False, suffix=Path(position_file.name).suffix, dir=temp_dir) as tmp:
                tmp.write(position_file.getbuffer())
                pos_path = tmp.name
            
            with tempfile.NamedTemporaryFile(delete=False, suffix=Path(trade_file.name).suffix, dir=temp_dir) as tmp:
                tmp.write(trade_file.getbuffer())
                trade_path = tmp.name
            
            # Handle mapping file
            if use_default_mapping:
                map_path = "futures mapping.csv"
            elif mapping_file:
                with tempfile.NamedTemporaryFile(delete=False, suffix='.csv', dir=temp_dir) as tmp:
                    tmp.write(mapping_file.getbuffer())
                    map_path = tmp.name
            else:
                st.error("No mapping file available")
                return False
            
            # Parse positions
            input_parser = InputParser(map_path)
            positions = input_parser.parse_file(pos_path)
            
            if not positions:
                st.error("❌ No positions found")
                return False
            
            st.success(f"✅ Parsed {len(positions)} positions")
            
            # Parse trades
            trade_parser = TradeParser(map_path)
            
            if trade_path.endswith('.csv'):
                trade_df = pd.read_csv(trade_path, header=None)
            else:
                trade_df = pd.read_excel(trade_path, header=None)
            
            trades = trade_parser.parse_trade_file(trade_path)
            
            if not trades:
                st.error("❌ No trades found")
                return False
            
            st.success(f"✅ Parsed {len(trades)} trades")
            
            # Process trades
            position_manager = PositionManager()
            starting_positions_df = position_manager.initialize_from_positions(positions)
            
            trade_processor = TradeProcessor(position_manager)
            output_gen = OutputGenerator(".")  # Use current directory for web
            
            parsed_trades_df = output_gen.create_trade_dataframe_from_positions(trades)
            processed_trades_df = trade_processor.process_trades(trades, trade_df)
            final_positions_df = position_manager.get_final_positions()
            
            # Store in session state (keep DataFrames in memory)
            st.session_state.dataframes['stage1'] = {
                'parsed_trades': parsed_trades_df,
                'starting_positions': starting_positions_df,
                'processed_trades': processed_trades_df,
                'final_positions': final_positions_df
            }
            st.session_state.stage1_complete = True
            st.session_state.processed_trades_for_acm = processed_trades_df
            
            # Display metrics
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Starting Positions", len(starting_positions_df))
            with col2:
                st.metric("Trades Processed", len(trades))
            with col3:
                st.metric("Final Positions", len(final_positions_df))
            
            st.success("✅ Stage 1 Complete!")
            
            # Clean up temp files
            try:
                os.unlink(pos_path)
                os.unlink(trade_path)
                if not use_default_mapping:
                    os.unlink(map_path)
            except:
                pass
            
            return True
            
    except Exception as e:
        st.error(f"❌ Error in Stage 1: {str(e)}")
        logger.error(traceback.format_exc())
        return False

def process_stage2_web(use_default_schema, custom_schema_file):
    """Process Stage 2 with web-safe file handling"""
    try:
        with st.spinner("Processing Stage 2..."):
            if 'processed_trades_for_acm' not in st.session_state:
                st.error("❌ Stage 1 must be completed first")
                return False
            
            processed_trades_df = st.session_state.processed_trades_for_acm
            
            # Initialize ACM Mapper
            if use_default_schema:
                acm_mapper = ACMMapper()
            else:
                if not custom_schema_file:
                    st.error("❌ Please upload a custom schema file")
                    return False
                
                temp_dir = get_temp_dir()
                with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx', dir=temp_dir) as tmp:
                    tmp.write(custom_schema_file.getbuffer())
                    schema_path = tmp.name
                
                acm_mapper = ACMMapper(schema_path)
            
            # Process to ACM format
            mapped_df, errors_df = acm_mapper.process_trades_to_acm(processed_trades_df)
            
            # Store in session state
            st.session_state.dataframes['stage2'] = {
                'mapped': mapped_df,
                'errors': errors_df
            }
            st.session_state.stage2_complete = True
            
            # Display results
            col1, col2 = st.columns(2)
            with col1:
                st.metric("Records Mapped", len(mapped_df))
            with col2:
                st.metric("Validation Errors", len(errors_df))
            
            if len(errors_df) == 0:
                st.success("✅ Stage 2 Complete! No validation errors.")
            else:
                st.warning(f"⚠️ Stage 2 Complete with {len(errors_df)} validation errors.")
            
            return True
            
    except Exception as e:
        st.error(f"❌ Error in Stage 2: {str(e)}")
        logger.error(traceback.format_exc())
        return False

def display_pipeline_overview():
    """Display pipeline overview"""
    st.header("Pipeline Overview")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.info("""
        **Stage 1: Strategy Processing**
        - Parse positions and trades
        - Assign FULO/FUSH strategies
        - Track position changes
        """)
        if st.session_state.stage1_complete:
            st.success("✅ Complete")
    
    with col2:
        st.info("""
        **Stage 2: ACM Mapping**
        - Convert to ACM format
        - Validate fields
        - Generate output CSV
        """)
        if st.session_state.stage2_complete:
            st.success("✅ Complete")

def display_stage1_results():
    """Display Stage 1 results"""
    st.header("Stage 1 Results")
    
    if not st.session_state.stage1_complete:
        st.info("Stage 1 has not been run yet.")
        return
    
    data = st.session_state.dataframes.get('stage1', {})
    
    if data:
        tabs = st.tabs(["Processed Trades", "Starting Positions", "Final Positions"])
        
        with tabs[0]:
            st.dataframe(data.get('processed_trades', pd.DataFrame()))
        
        with tabs[1]:
            st.dataframe(data.get('starting_positions', pd.DataFrame()))
        
        with tabs[2]:
            st.dataframe(data.get('final_positions', pd.DataFrame()))

def display_stage2_results():
    """Display Stage 2 results"""
    st.header("Stage 2 Results")
    
    if not st.session_state.stage2_complete:
        st.info("Stage 2 has not been run yet.")
        return
    
    data = st.session_state.dataframes.get('stage2', {})
    
    if data:
        tabs = st.tabs(["ACM Mapped", "Errors"])
        
        with tabs[0]:
            st.dataframe(data.get('mapped', pd.DataFrame()))
        
        with tabs[1]:
            errors_df = data.get('errors', pd.DataFrame())
            if errors_df.empty:
                st.success("No validation errors!")
            else:
                st.dataframe(errors_df)

def display_downloads_web():
    """Display downloads section for web deployment"""
    st.header("📥 Download Outputs")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("Stage 1 Outputs")
        
        if st.session_state.stage1_complete:
            data = st.session_state.dataframes.get('stage1', {})
            
            # Processed Trades
            if 'processed_trades' in data:
                csv = data['processed_trades'].to_csv(index=False)
                st.download_button(
                    "📄 Download Processed Trades",
                    csv,
                    file_name=f"processed_trades_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv"
                )
            
            # Final Positions
            if 'final_positions' in data:
                csv = data['final_positions'].to_csv(index=False)
                st.download_button(
                    "📊 Download Final Positions",
                    csv,
                    file_name=f"final_positions_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv"
                )
        else:
            st.info("No Stage 1 outputs available")
    
    with col2:
        st.subheader("Stage 2 Outputs")
        
        if st.session_state.stage2_complete:
            data = st.session_state.dataframes.get('stage2', {})
            
            # ACM Mapped
            if 'mapped' in data:
                csv = data['mapped'].to_csv(index=False)
                st.download_button(
                    "📋 Download ACM ListedTrades",
                    csv,
                    file_name=f"acm_listedtrades_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv"
                )
            
            # Errors
            if 'errors' in data and not data['errors'].empty:
                csv = data['errors'].to_csv(index=False)
                st.download_button(
                    "⚠️ Download Errors",
                    csv,
                    file_name=f"acm_errors_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv"
                )
        else:
            st.info("No Stage 2 outputs available")

if __name__ == "__main__":
    main()