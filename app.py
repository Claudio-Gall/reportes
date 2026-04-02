import streamlit as st
import pandas as pd
import io
import plotly.graph_objects as go

st.set_page_config(page_title="Generador de Reportes NI43101", layout="wide", page_icon="⛏️")

st.title("⛏️ Generador de Reporte Visual NI43101")
st.markdown("Sube el archivo Excel, y se completará automáticamente la tabla derecha (azul) manteniendo la tabla izquierda intacta. **Puedes sacar un pantallazo directo a la tabla generada para pegarla en tu PPT.**")

st.sidebar.header("📁 Cargar Datos")
uploaded_file = st.sidebar.file_uploader("Sube tu archivo de datos aquí (Excel o CSV)", type=["xls", "xlsx", "csv"])

# Datos estáticos (Tabla Izquierda en Plomo)
STATIC_DATA = {
    "1. In situ Fresh Oxide/Mixed": {
        "left_title": "NI43101 - In situ Fresh Oxide/Mixed",
        "right_title": "In situ Fresh Oxide/Mixed",
        "ind": ["14757", "0.50", "237", "14.15", "6714", "0", "0", "0.66", "312"],
        "inf": ["695", "0.30", "7", "5.71", "128", "0", "0", "0.38", "8"]
    },
    "2. In situ Fresh Sulfide": {
        "left_title": "NI43101 - In situ Fresh Sulfide",
        "right_title": "In situ Fresh Sulfide",
        "ind": ["56635", "0.70", "1275", "12.24", "22291", "0.04", "50", "0.88", "1606"],
        "inf": ["695", "0.30", "7", "5.71", "128", "0.04", "19", "0.69", "549"]
    },
    "3. Total In situ Fresh Ore": {
        "left_title": "NI43101 \u2013 Total In situ Fresh Ore",
        "right_title": "Total In situ Fresh Ore",
        "ind": ["71392", "0.66", "1512", "12.64", "29005", "0.04", "50", "0.84", "1918"],
        "inf": ["25267", "0.55", "449", "8.89", "7219", "0.04", "19", "0.69", "557"]
    },
    "4. Dumps Oxide": {
        "left_title": "NI43101 - Dumps Oxide",
        "right_title": "Dumps Oxide",
        "ind": ["4772", "0.68", "104", "11.97", "1836", "0", "0", "0.81", "125"],
        "inf": ["", "", "", "", "", "", "", "", ""]
    },
    "5. Dumps Mixed": {
        "left_title": "NI43101 - Dumps Mixed",
        "right_title": "Dumps Mixed",
        "ind": ["4226", "0.68", "92", "11.54", "1568", "0", "0", "0.81", "110"],
        "inf": ["", "", "", "", "", "", "", "", ""]
    },
    "6. Dumps Sulfide": {
        "left_title": "NI43101 - Dumps Sulfide",
        "right_title": "Dumps Sulfide",
        "ind": ["1498", "0.46", "22", "17.11", "824", "0", "0", "0.65", "31"],
        "inf": ["", "", "", "", "", "", "", "", ""]
    },
    "7. Total Oxide/Mixed": {
        "left_title": "NI43101 - Total Oxide/Mixed",
        "right_title": "Total Oxide/Mixed",
        "ind": ["23755", "0.57", "434", "13.25", "10118", "0", "0", "0.72", "547"],
        "inf": ["695", "0.31", "7", "5.73", "128", "0", "0", "0.38", "8"]
    },
    "8. Total Sulfide": {
        "left_title": "NI43101 - Total Sulfide",
        "right_title": "Total Sulfide",
        "ind": ["58133", "0.69", "1297", "12.37", "23115", "0.04", "50", "0.88", "1637"],
        "inf": ["24572", "0.56", "439", "8.98", "7091", "0.04", "19", "0.69", "549"]
    }
}

@st.cache_data
def process_data(df_raw, is_csv=False):
    header_idx = 0
    # Buscar el header real si estamos en Excel
    if not is_csv:
        for i, row in df_raw.head(15).iterrows():
            row_str = " ".join([str(x).lower() for x in row.values if pd.notna(x)])
            if 'tonnes' in row_str or 'toneladas' in row_str or 'au' in row_str:
                header_idx = i
                break
                
    # Renombrar columnas con las correctas y descartar basura superior
    df = df_raw.iloc[header_idx+1:].copy()
    df.columns = [str(c).strip().lower() for c in df_raw.iloc[header_idx].values]
    
    # Mapeo
    col_mapping = {}
    if 'tipo' in df.columns: col_mapping['tipo'] = 'tipo'
    else: col_mapping['tipo'] = df.columns[0]
        
    if 'type' in df.columns: col_mapping['rock_type'] = 'type'

    if 'material' in df.columns:
        col_mapping['material'] = 'material'
    else:
        for c in df.columns:
            if 'material' in c:
                col_mapping['material'] = c; break
        if 'material' not in col_mapping and len(df.columns) > 2:
            col_mapping['material'] = df.columns[2]

    for c in df.columns:
        if 'class' in c or 'clase' in c or 'categ' in c:
            col_mapping['clase'] = c; break

    def find_col(p_names):
        for p in p_names:
            if p in df.columns: return p
        return None
        
    col_mapping['tonnes'] = find_col(['tonnes', 'toneladas', 't', 'kt']) or 'tonnes'
    col_mapping['au'] = find_col(['au']) or 'au'
    col_mapping['ag'] = find_col(['ag']) or 'ag'
    col_mapping['cu'] = find_col(['cu']) or 'cu'
    col_mapping['aueq'] = find_col(['aueq', 'au eq', 'equi']) or 'aueq'

    try:
        df_clean = df.rename(columns={v: k for k, v in col_mapping.items()})
        valid_cols = ['rock_type', 'tipo', 'material', 'clase', 'tonnes', 'au', 'ag', 'cu', 'aueq']
        df_clean = df_clean.loc[:, df_clean.columns.intersection(valid_cols)]
        
        if 'rock_type' not in df_clean.columns:
            df_clean['rock_type'] = 'ore'
            
    except Exception as e:
        return None, f"Error al mapear columnas. Detalle: {e}"

    df_clean['rock_type'] = df_clean['rock_type'].astype(str).str.lower().str.strip()
    df_clean['tipo'] = df_clean['tipo'].astype(str).str.lower().str.strip()
    df_clean['material'] = df_clean['material'].astype(str).str.lower().str.strip()
    df_clean['clase'] = df_clean['clase'].astype(str).str.lower().str.strip()
    
    for col in ['tonnes', 'au', 'ag', 'cu', 'aueq']:
        df_clean[col] = pd.to_numeric(df_clean[col], errors='coerce').fillna(0)
        
    return df_clean, "OK"

def calc_formatted_row(df_subset, cls_aliases):
    mask = df_subset['clase'].isin(cls_aliases)
    r = df_subset[mask]
    
    if r.empty or r['tonnes'].sum() == 0:
        return ["", "", "", "", "", "", "", "", ""]
        
    tot_tonnes = r['tonnes'].sum()
    kt = tot_tonnes / 1000
    au = (r['tonnes'] * r['au']).sum() / tot_tonnes
    koz_au = (r['tonnes'] * r['au']).sum() / 31.1035 / 1000
    ag = (r['tonnes'] * r['ag']).sum() / tot_tonnes
    koz_ag = (r['tonnes'] * r['ag']).sum() / 31.1035 / 1000
    cu = (r['tonnes'] * r['cu']).sum() / tot_tonnes
    cu_mlbs = tot_tonnes * cu / 100 * 2204.62 / 1000000
    aueq = (r['tonnes'] * r['aueq']).sum() / tot_tonnes
    koz_aueq = (r['tonnes'] * r['aueq']).sum() / 31.1035 / 1000
    
    return [
        f"{round(kt)}",
        f"{au:.2f}",
        f"{round(koz_au)}",
        f"{ag:.2f}",
        f"{round(koz_ag)}",
        f"{cu:.2f}",
        f"{round(cu_mlbs)}",
        f"{aueq:.2f}",
        f"{round(koz_aueq)}"
    ]

def generate_html_block(data):
    def row_html(categ, row_data, bg_color):
        cells = "".join([f'<td style="padding: 3px 5px; border: 1px solid white; text-align: {"left" if i==0 else "right"};">{v}</td>' for i, v in enumerate([categ] + row_data)])
        return f'<tr style="background-color: {bg_color};">{cells}</tr>'
    
    headers = ["Categ", "Kt", "Au", "Koz Au", "Ag", "Koz Ag", "Cu", "Cu Klbs", "Au_eq", "Au_ Eq_Oz"]
    headers_html = "".join([f'<th style="padding: 3px 5px; border: 1px solid white; text-align: left; font-weight: normal; color: #333;">{h}</th>' for h in headers])
    
    html = ""
    for k, v in data.items():
        left_table = f"""
        <table style="width: 100%; border-collapse: collapse; font-size: 11px; margin: 0;">
            <tr style="background-color: #cbcbcb;">{headers_html}</tr>
            {row_html('Indicated', v['ind'], '#f2f2f2')}
            {row_html('Inferred', v['inf'], '#e6e6e6')}
        </table>
        """
        
        right_table = f"""
        <table style="width: 100%; border-collapse: collapse; font-size: 11px; margin: 0;">
            <tr style="background-color: #cbcbcb;">{headers_html}</tr>
            {row_html('Indicated', v['right_ind'], '#f2f2f2')}
            {row_html('Inferred', v['right_inf'], '#e6e6e6')}
        </table>
        """
        
        html += f"""
        <div style="display: flex; gap: 4px; margin-bottom: 4px; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;">
            <div style="flex: 1;">
                <div style="background-color: #8c8c8c; color: white; text-align: center; font-weight: bold; padding: 4px; font-size: 12px; border: 1px solid white;">{v['left_title']}</div>
                {left_table}
            </div>
            <div style="flex: 1;">
                <div style="background-color: #0b5e82; color: white; text-align: center; font-weight: bold; padding: 4px; font-size: 12px; border: 1px solid white;">{v['right_title']}</div>
                {right_table}
            </div>
        </div>
        """
        
    return f"""
    <div style="background-color: white; padding: 10px; display: inline-block; width: 100%; min-width: 1000px; max-width: 1200px;">
        {html}
    </div>
    """

def calc_pit_row(df_clean, material_aliases):
    cls_aliases = ['indikado', 'indicated', 'indicado']
    df_ore = df_clean[(df_clean['rock_type'] == 'ore') & (df_clean['material'].isin(material_aliases)) & (df_clean['clase'].isin(cls_aliases))]
    df_waste = df_clean[(df_clean['rock_type'].isin(['waste', 'dump', 'waste dump'])) & (df_clean['material'].isin(material_aliases)) & (df_clean['clase'].isin(cls_aliases))]
    
    tot_ore = df_ore['tonnes'].sum() if not df_ore.empty else 0
    mt_ore = tot_ore / 1_000_000
    
    au = (df_ore['tonnes'] * df_ore['au']).sum() / tot_ore if tot_ore else 0
    koz_au = (df_ore['tonnes'] * df_ore['au']).sum() / 31.1035 / 1000 if tot_ore else 0
    ag = (df_ore['tonnes'] * df_ore['ag']).sum() / tot_ore if tot_ore else 0
    koz_ag = (df_ore['tonnes'] * df_ore['ag']).sum() / 31.1035 / 1000 if tot_ore else 0
    cu = (df_ore['tonnes'] * df_ore['cu']).sum() / tot_ore if tot_ore else 0
    cu_mlbs = tot_ore * cu / 100 * 2204.62 / 1000000 if tot_ore else 0
    aueq = (df_ore['tonnes'] * df_ore['aueq']).sum() / tot_ore if tot_ore else 0
    koz_aueq = (df_ore['tonnes'] * df_ore['aueq']).sum() / 31.1035 / 1000 if tot_ore else 0
    
    tot_waste = df_waste['tonnes'].sum() if not df_waste.empty else 0
    mt_waste = tot_waste / 1_000_000
    
    sr = mt_waste / mt_ore if mt_ore > 0 else 0
    
    return [
        f"{mt_ore:.1f}" if mt_ore else "",
        f"{au:.2f}" if tot_ore else "",
        f"{round(koz_au)}" if tot_ore else "",
        f"{ag:.2f}" if tot_ore else "",
        f"{round(koz_ag)}" if tot_ore else "",
        f"{cu:.2f}" if tot_ore else "",
        f"{round(cu_mlbs)}" if tot_ore else "",
        f"{aueq:.2f}" if tot_ore else "",
        f"{round(koz_aueq)}" if tot_ore else "",
        f"{mt_waste:.1f}" if mt_waste else "0.0",
        f"{sr:.2f}" if mt_ore > 0 else "0.00"
    ]

def generate_pit_table_html(df_clean):
    ox_data = calc_pit_row(df_clean, ['oxido', 'óxido'])
    mix_data = calc_pit_row(df_clean, ['mixto'])
    sul_data = calc_pit_row(df_clean, ['sulfuros', 'sulfuro', 'sulfide'])
    
    def row_html(label, data, bg_color):
        cells = "".join([f'<td style="padding: 4px 6px; border: 1px solid white; text-align: {"left" if i==0 else "center"}; color: #333;">{v}</td>' for i, v in enumerate([label] + data)])
        return f'<tr style="background-color: {bg_color};">{cells}</tr>'
    
    headers = ["", "Ore<br>(Mt)", "Au<br>(g/t)", "Au<br>Koz", "Ag<br>(g/t)", "Ag<br>Koz", "Cu<br>(%)", "Cu<br>(Klbs)", "Au_eq<br>(g/t)", "Au_Eq<br>(Oz)", "Waste<br>(Mt)", "SR"]
    headers_html = "".join([f'<th style="padding: 4px 6px; border: 1px solid white; text-align: center; font-weight: normal; color: #333;">{h}</th>' for h in headers])
    
    return f"""
    <div style="background-color: white; padding: 0 10px 10px 10px; display: flex; gap: 4px; margin-top: -10px; width: 100%; min-width: 1000px; max-width: 1200px; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 13px; box-sizing: border-box;">
        <div style="flex: 1;"></div>
        <div style="flex: 1;">
            <table style="width: 100%; border-collapse: collapse; margin-top: 5px; border: 1px solid white;">
                <tr>
                    <th colspan="12" style="background-color: #0b5e82; color: white; text-align: center; font-weight: bold; padding: 6px; font-size: 16px; border: 1px solid white;">Optimal pit limits (Indicated)</th>
                </tr>
                <tr style="background-color: #d1d7db;">{headers_html}</tr>
                {row_html('Oxide', ox_data, '#e2e6e9')}
                {row_html('Mixed', mix_data, '#d1d7db')}
                {row_html('Sulfide', sul_data, '#e2e6e9')}
            </table>
        </div>
    </div>
    """

if uploaded_file is not None:
    try:
        is_csv = uploaded_file.name.endswith('.csv')
        df_raw = pd.read_csv(uploaded_file, header=None) if is_csv else pd.read_excel(uploaded_file, header=None)
        
        df_clean, msg = process_data(df_raw, is_csv=is_csv)
        
        if df_clean is None:
            st.error(msg)
        else:
            groups = {
                "1. In situ Fresh Oxide/Mixed": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'hardrock') & (x['material'].isin(['oxido', 'mixto', 'óxido'])),
                "2. In situ Fresh Sulfide": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'hardrock') & (x['material'].isin(['sulfuros', 'sulfuro', 'sulfide'])),
                "3. Total In situ Fresh Ore": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'hardrock'),
                "4. Dumps Oxide": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'dump') & (x['material'].isin(['oxido', 'óxido'])),
                "5. Dumps Mixed": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'dump') & (x['material'] == 'mixto'),
                "6. Dumps Sulfide": lambda x: (x['rock_type'] == 'ore') & (x['tipo'] == 'dump') & (x['material'].isin(['sulfuros', 'sulfuro', 'sulfide'])),
                "7. Total Oxide/Mixed": lambda x: (x['rock_type'] == 'ore') & x['material'].isin(['oxido', 'mixto', 'óxido']),
                "8. Total Sulfide": lambda x: (x['rock_type'] == 'ore') & x['material'].isin(['sulfuros', 'sulfuro', 'sulfide']),
            }
            
            display_data = {}
            for gname, cond in groups.items():
                subset = df_clean[cond(df_clean)]
                right_ind = calc_formatted_row(subset, ['indikado', 'indicated', 'indicado'])
                right_inf = calc_formatted_row(subset, ['inferido', 'inferred'])
                
                display_data[gname] = STATIC_DATA[gname].copy()
                display_data[gname]['right_ind'] = right_ind
                display_data[gname]['right_inf'] = right_inf
                
            st.markdown("### Resultado: Plantilla Visual (Perfecta para Screenshots)")
            html_master = generate_html_block(display_data) + generate_pit_table_html(df_clean)
            st.components.v1.html(html_master, height=1300, scrolling=False)

            # Opcional Excel Export (mismo código base)
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                # Escribir raw df_clean to Excel para que usuario lo tenga
                df_clean.to_excel(writer, sheet_name='Datos_Limpios', index=False)
                
            st.download_button("📥 Descargar Datos Procesados", data=output.getvalue(), file_name="reporte_data.xlsx")

            st.markdown("---")
            st.markdown("## 📊 Dashboard Ejecutivo: Balance de Reservas (Modelo Base vs Actualizado)")
            st.markdown("Comparativa de los principales indicadores entre el reporte base y la nueva actualización del Excel (sólo categoría **Indicado**).")
            
            def get_val(g, side, idx):
                val = display_data[g][side][idx]
                try: return float(str(val).replace(',', ''))
                except: return 0.0

            blocks = ["1. In situ Fresh Oxide/Mixed", "2. In situ Fresh Sulfide", "4. Dumps Oxide", "5. Dumps Mixed", "6. Dumps Sulfide"]
            names = ["In situ Oxi/Mix", "In situ Sulf", "Dumps Oxide", "Dumps Mixed", "Dumps Sulf"]

            deltas_ind = []
            cum_max = 0
            curr = 0
            for b in blocks:
                b_koz = get_val(b, "ind", 2)
                c_koz = get_val(b, "right_ind", 2)
                d = c_koz - b_koz
                deltas_ind.append(d)
                curr += d
                if curr > cum_max: cum_max = curr
                
            fig1 = go.Figure(go.Waterfall(
                name="Variación Au Koz", orientation="v",
                measure=["relative"] * len(names) + ["total"],
                x=names + ["Neto Total"],
                textposition="outside",
                text=[f"{d:+.0f}" for d in deltas_ind] + [f"{sum(deltas_ind):+.0f}"],
                y=deltas_ind + [sum(deltas_ind)],
                connector={"line":{"color":"rgb(63, 63, 63)"}},
                decreasing={"marker":{"color":"#d62728"}},
                increasing={"marker":{"color":"#2ca02c"}},
                totals={"marker":{"color":"#0b5e82"}}
            ))
            fig1.update_layout(title="Variación Neta de Oro Contenido por Zona (Koz Au)", template='plotly_white', margin=dict(t=50))
            if cum_max > 0:
                fig1.update_yaxes(range=[None, cum_max * 1.15])

            groups_to_plot = ["7. Total Oxide/Mixed", "8. Total Sulfide"]
            labels_tot = ["Óxidos / Mixtos (Total)", "Sulfuros (Total)"]
            
            kt_base = [get_val(g, "ind", 0) for g in groups_to_plot]
            kt_current = [get_val(g, "right_ind", 0) for g in groups_to_plot]
            
            fig2 = go.Figure(data=[
                go.Bar(name='Modelo Base', x=labels_tot, y=kt_base, marker_color='#8c8c8c', text=kt_base, textposition='auto'),
                go.Bar(name='Modelo Nuevo', x=labels_tot, y=kt_current, marker_color='#0b5e82', text=kt_current, textposition='auto')
            ])
            fig2.update_layout(title="Comparativa de Mineral Extraíble (Kt)", barmode='group', template='plotly_white')

            au_base = [get_val(g, "ind", 1) for g in groups_to_plot]
            au_current = [get_val(g, "right_ind", 1) for g in groups_to_plot]
            
            fig3 = go.Figure(data=[
                go.Scatter(name='Leyes Base (Au g/t)', x=labels_tot, y=au_base, mode='lines+markers+text', text=au_base, textposition='top center', line=dict(color='#8c8c8c', width=3), marker=dict(size=12)),
                go.Scatter(name='Leyes Nuevas (Au g/t)', x=labels_tot, y=au_current, mode='lines+markers+text', text=au_current, textposition='bottom center', line=dict(color='#0b5e82', width=3), marker=dict(size=12))
            ])
            fig3.update_layout(title="Comparativa de Leyes Promedio (Au g/t)", template='plotly_white', yaxis=dict(range=[0, max(max(au_base), max(au_current))*1.5]))

            st.plotly_chart(fig1, use_container_width=True)
            c1, c2 = st.columns(2)
            with c1: st.plotly_chart(fig2, use_container_width=True)
            with c2: st.plotly_chart(fig3, use_container_width=True)

            # --- NUEVOS GRÁFICOS ESTRATÉGICOS ---
            st.markdown("### 💎 Perspectiva Estratégica para Inversionistas & Directorio")

            # 1. BUBBLE CHART (Desplazamiento de Bloques)
            fig4 = go.Figure()
            for g, name in zip(["7. Total Oxide/Mixed", "8. Total Sulfide"], ["Óxidos / Mixtos", "Sulfuros"]):
                kt_b, au_b, koz_b = get_val(g, 'ind', 0), get_val(g, 'ind', 1), get_val(g, 'ind', 2)
                kt_n, au_n, koz_n = get_val(g, 'right_ind', 0), get_val(g, 'right_ind', 1), get_val(g, 'right_ind', 2)
                
                # Base
                fig4.add_trace(go.Scatter(x=[kt_b], y=[au_b], mode='markers+text', text=[f"{name} (Antiguo)"], textposition="bottom center",
                                          marker=dict(size=max(koz_b/50, 15), color='#8c8c8c', line=dict(width=2, color='#555')), name=f"Base {name}", showlegend=False))
                # Nuevo
                fig4.add_trace(go.Scatter(x=[kt_n], y=[au_n], mode='markers+text', text=[f"{name} (Nuevo)"], textposition="top center",
                                          marker=dict(size=max(koz_n/50, 15), color='#0b5e82', line=dict(width=2, color='#042a3b')), name=f"Nuevo {name}", showlegend=False))
                
                # Vector Flecha
                fig4.add_annotation(x=kt_n, y=au_n, ax=kt_b, ay=au_b, xref="x", yref="y", axref="x", ayref="y",
                                    showarrow=True, arrowhead=2, arrowsize=1.5, arrowwidth=2, arrowcolor="#1385b5")
            
            fig4.update_layout(title="Desplazamiento Riesgo/Valor (Burbuja = Oro Contenido Koz Au)", xaxis_title="Tonelaje Total Extraíble (Kt)", yaxis_title="Ley Promedio (Au g/t)", template='plotly_white')
            
            # 2. SUNBURST (Tipología del Oro Nuevo)
            labels_sb = ["Oro Total", "In situ", "Dumps", "IS - Oxi/Mix", "IS - Sulf", "D - Oxi", "D - Mix", "D - Sulf"]
            parents_sb = ["", "Oro Total", "Oro Total", "In situ", "In situ", "Dumps", "Dumps", "Dumps"]
            v_is_oxi, v_is_sulf = get_val("1. In situ Fresh Oxide/Mixed", "right_ind", 2), get_val("2. In situ Fresh Sulfide", "right_ind", 2)
            v_d_ox, v_d_mix, v_d_sulf = get_val("4. Dumps Oxide", "right_ind", 2), get_val("5. Dumps Mixed", "right_ind", 2), get_val("6. Dumps Sulfide", "right_ind", 2)
            
            v_insitu, v_dumps = v_is_oxi + v_is_sulf, v_d_ox + v_d_mix + v_d_sulf
            v_total = v_insitu + v_dumps
            values_sb = [v_total, v_insitu, v_dumps, v_is_oxi, v_is_sulf, v_d_ox, v_d_mix, v_d_sulf]
            text_sb = [f"{v:,.0f} Koz" for v in values_sb]
            
            fig5 = go.Figure(go.Sunburst(
                labels=labels_sb, parents=parents_sb, values=values_sb, maxdepth=3,
                marker=dict(colors=["#0b5e82", "#1385b5", "#6fb9d6", "#ff9900", "#ff4400", "#ffaa33", "#ffbb66", "#883300"]),
                hovertext=text_sb, hoverinfo="label+text"
            ))
            fig5.update_layout(title="Radiografía Estructural (Origen del Oro / Koz Au)", margin=dict(t=40, l=0, r=0, b=0), template='plotly_white')

            # 3. RADAR CHART (Huella Poligonal)
            metals = ['Oro (Koz)', 'Plata (Koz)', 'Cobre (Klbs)', 'Au_Eq (Koz)']
            def sum_metals(side):
                return [
                    get_val("7. Total Oxide/Mixed", side, 2) + get_val("8. Total Sulfide", side, 2),
                    get_val("7. Total Oxide/Mixed", side, 4) + get_val("8. Total Sulfide", side, 4),
                    get_val("7. Total Oxide/Mixed", side, 6) + get_val("8. Total Sulfide", side, 6),
                    get_val("7. Total Oxide/Mixed", side, 8) + get_val("8. Total Sulfide", side, 8)
                ]
            base_m, new_m = sum_metals('ind'), sum_metals('right_ind')
            max_m = [max(b, n) for b, n in zip(base_m, new_m)]
            base_norm = [b/m*100 if m else 0 for b, m in zip(base_m, max_m)]
            new_norm = [n/m*100 if m else 0 for n, m in zip(new_m, max_m)]
            
            fig6 = go.Figure()
            fig6.add_trace(go.Scatterpolar(r=base_norm, theta=metals, fill='toself', name='Modelo Base', marker=dict(color='#8c8c8c')))
            fig6.add_trace(go.Scatterpolar(r=new_norm, theta=metals, fill='toself', name='Nuevo Modelo', marker=dict(color='#0b5e82')))
            fig6.update_layout(polar=dict(radialaxis=dict(visible=False, range=[0, 100])), showlegend=True, title="Huella Metalúrgica (Desarrollo Multimetal %)", template='plotly_white')

            st.plotly_chart(fig4, use_container_width=True)
            c3, c4 = st.columns(2)
            with c3: st.plotly_chart(fig5, use_container_width=True)
            with c4: st.plotly_chart(fig6, use_container_width=True)

    except Exception as e:
        st.error(f"Error procesando el archivo: {e}")
        st.info("Asegúrate de subir el archivo correcto.")
else:
    st.info("👈 Sube el archivo Excel para ver el panel renderizado.")
