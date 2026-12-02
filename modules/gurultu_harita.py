import base64
import io
import json
import streamlit as st
import streamlit.components.v1 as components
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from PIL import Image, ImageDraw
from docx import Document
from docx.shared import Inches


def _fit_bg_with_margin(pil_img, canvas_w=900, canvas_h=500, margin_ratio=0.82):
    base = Image.new("RGB", (canvas_w, canvas_h), "#FFFFFF")
    if pil_img is None:
        return base
    max_w = int(canvas_w * margin_ratio)
    max_h = int(canvas_h * margin_ratio)
    resized = pil_img.copy()
    resized.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
    ox = (canvas_w - resized.width) // 2
    oy = (canvas_h - resized.height) // 2
    base.paste(resized, (ox, oy))
    draw = ImageDraw.Draw(base)
    draw.rectangle([ox, oy, ox + resized.width, oy + resized.height], outline="#94A3B8", width=1)
    return base


def _image_to_data_url(pil_img):
    if pil_img is None:
        return ""
    fitted = _fit_bg_with_margin(pil_img, 900, 500, margin_ratio=0.82)
    buf = io.BytesIO()
    fitted.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
    return f"data:image/png;base64,{b64}"


def _segments_intersect(ax, ay, bx, by, cx, cy, dx, dy):
    def ccw(p1x, p1y, p2x, p2y, p3x, p3y):
        return (p3y - p1y) * (p2x - p1x) > (p2y - p1y) * (p3x - p1x)

    return (ccw(ax, ay, cx, cy, dx, dy) != ccw(bx, by, cx, cy, dx, dy)) and (
        ccw(ax, ay, bx, by, cx, cy) != ccw(ax, ay, bx, by, dx, dy)
    )


def _render_cad_plan(width, height, walls, machines, bg_img=None):
    img = _fit_bg_with_margin(bg_img, width, height, margin_ratio=0.82)
    draw = ImageDraw.Draw(img)

    if bg_img is None:
        for gx in range(0, width, 40):
            draw.line([(gx, 0), (gx, height)], fill="#F1F5F9", width=1)
        for gy in range(0, height, 40):
            draw.line([(0, gy), (width, gy)], fill="#F1F5F9", width=1)

    for m in machines:
        x, y, mw, mh = int(m["x"]), int(m["y"]), int(m["w"]), int(m["h"])
        draw.rectangle([x, y, x + mw, y + mh], fill="#E2E8F0", outline="#334155", width=2)
        draw.line([(x, y), (x + mw, y + mh)], fill="#94A3B8", width=1)
        draw.text((x + 6, y + 6), str(m.get("ad", "Makine")), fill="#0F172A")

    for w in walls:
        x1, y1, x2, y2 = int(w["x1"]), int(w["y1"]), int(w["x2"]), int(w["y2"])
        atten = float(w.get("atten", 15))
        lw = 6 if atten >= 22 else (4 if atten >= 15 else 2)
        color = "#0F172A" if atten >= 22 else ("#2563EB" if atten >= 15 else "#059669")
        draw.line([(x1, y1), (x2, y2)], fill=color, width=lw)

    return img


def render_gurultu_harita_module():
    st.subheader("📐 Gürültü Haritalama & Akustik Analiz Stüdyosu")

    if "gh_walls" not in st.session_state:
        st.session_state.gh_walls = [
            {"x1": 140, "y1": 90, "x2": 760, "y2": 90, "tip": "Dış Duvar (Betonarme)", "atten": 25},
            {"x1": 760, "y1": 90, "x2": 760, "y2": 410, "tip": "Dış Duvar (Betonarme)", "atten": 25},
            {"x1": 760, "y1": 410, "x2": 140, "y2": 410, "tip": "Dış Duvar (Betonarme)", "atten": 25},
            {"x1": 140, "y1": 410, "x2": 140, "y2": 90, "tip": "Dış Duvar (Betonarme)", "atten": 25},
            {"x1": 140, "y1": 210, "x2": 320, "y2": 210, "tip": "Ofis Bölme / Sandviç Panel", "atten": 20},
            {"x1": 320, "y1": 90, "x2": 320, "y2": 210, "tip": "Ofis Bölme / Sandviç Panel", "atten": 20},
        ]

    if "gh_machines" not in st.session_state:
        st.session_state.gh_machines = [
            {"x": 390, "y": 230, "w": 110, "h": 70, "ad": "Hidrolik Pres"},
            {"x": 560, "y": 220, "w": 120, "h": 80, "ad": "CNC Torna Hattı"},
            {"x": 590, "y": 115, "w": 90, "h": 55, "ad": "Kompresör"},
        ]

    if "gh_points" not in st.session_state:
        st.session_state.gh_points = [
            {"Nokta": "N1 (Ofis İçi)", "X": 220, "Y": 150, "dBA": 62.0},
            {"Nokta": "N2 (Pres Önü)", "X": 445, "Y": 325, "dBA": 89.5},
            {"Nokta": "N3 (CNC Hattı)", "X": 620, "Y": 325, "dBA": 86.0},
            {"Nokta": "N4 (Kompresör)", "X": 635, "Y": 185, "dBA": 91.0},
            {"Nokta": "N5 (Sol Koridor)", "X": 220, "Y": 320, "dBA": 79.5},
            {"Nokta": "N6 (Sağ Alt)", "X": 710, "Y": 375, "dBA": 76.0},
        ]

    if "gh_bg_uploaded" not in st.session_state:
        st.session_state.gh_bg_uploaded = None

    gh_tab1, gh_tab2, gh_tab3, gh_tab4 = st.tabs([
        "1️⃣ Hazır Kroki & Çizim",
        "2️⃣ Ölçüm & Duvar Tabloları",
        "3️⃣ Gürültü Haritası",
        "4️⃣ Rapor (.docx)"
    ])

    with gh_tab1:
        col_top1, col_top2 = st.columns([2, 1])
        with col_top1:
            st.info("Hazır krokiyi sağdan yükleyip duvar/makine/nokta ekleyebilir, ardından **'Çizimi Kopyala'** ile yapıştırıp **'Çizimi Sisteme Kaydet'** butonuna basabilirsiniz.")
        with col_top2:
            up = st.file_uploader("Hazır Kroki Görseli (PNG/JPG)", type=["png", "jpg", "jpeg"], key="gh_bg_up")
            if up:
                st.session_state.gh_bg_uploaded = Image.open(up).convert("RGB")
            if st.session_state.gh_bg_uploaded and st.button("Hazır Krokiyi Kaldır", key="gh_rm_bg"):
                st.session_state.gh_bg_uploaded = None

        walls_json = json.dumps(st.session_state.gh_walls)
        machines_json = json.dumps(st.session_state.gh_machines)
        points_json = json.dumps(st.session_state.gh_points)
        bg_data_url = _image_to_data_url(st.session_state.gh_bg_uploaded)

        cad_editor_html = f"""
        <div style="font-family: 'Segoe UI', sans-serif; border: 1px solid #CBD5E1; border-radius: 10px; padding: 10px; background: #F8FAFC;">
            <div style="display:flex; flex-wrap:wrap; gap:6px; align-items:center; margin-bottom:8px; background:#FFFFFF; padding:6px 8px; border-radius:8px; border:1px solid #E2E8F0;">
                <button id="btnWall" onclick="setTool('wall')" style="padding:5px 10px; border-radius:6px; border:1px solid #2563EB; background:#2563EB; color:white; font-weight:600; font-size:12px; cursor:pointer;">🧱 Duvar Çiz</button>
                <button id="btnMachine" onclick="setTool('machine')" style="padding:5px 10px; border-radius:6px; border:1px solid #CBD5E1; background:#F1F5F9; color:#1E293B; font-weight:600; font-size:12px; cursor:pointer;">🏭 Makine Çiz</button>
                <button id="btnPoint" onclick="setTool('point')" style="padding:5px 10px; border-radius:6px; border:1px solid #CBD5E1; background:#F1F5F9; color:#1E293B; font-weight:600; font-size:12px; cursor:pointer;">🔴 Nokta Ekle</button>

                <select id="wallType" style="padding:4px 6px; border-radius:4px; border:1px solid #CBD5E1; font-size:12px;">
                    <option value="25">Betonarme / Tuğla (-25 dB)</option>
                    <option value="20" selected>Ofis Bölme / Panel (-20 dB)</option>
                    <option value="15">Akustik Paravan (-15 dB)</option>
                    <option value="10">Cam Bölme (-10 dB)</option>
                </select>

                <label style="font-size:12px; color:#334155; display:flex; align-items:center; gap:4px;">
                    <input type="checkbox" id="orthoMode" checked> Dik Çiz
                </label>

                <label style="font-size:12px; color:#334155; display:flex; align-items:center; gap:4px;">
                    Kroki Opaklık: <input type="range" id="bgOpacity" min="0.2" max="1" step="0.05" value="0.88" oninput="drawScene()" style="width:70px;">
                </label>

                <button onclick="undoLast()" style="padding:4px 8px; border-radius:6px; border:1px solid #CBD5E1; background:#FFF; font-size:12px; cursor:pointer;">↩️ Geri Al</button>
                <button onclick="clearAll()" style="padding:4px 8px; border-radius:6px; border:1px solid #FCA5A5; background:#FEF2F2; color:#B91C1C; font-size:12px; cursor:pointer;">🗑️ Temizle</button>
                <span id="coordInfo" style="margin-left:auto; font-family:monospace; font-size:12px; font-weight:bold; color:#1D4ED8;">X: 0, Y: 0</span>
            </div>

            <canvas id="cadCanvas" width="900" height="500" style="background:#FFFFFF; border:1.5px solid #94A3B8; cursor:crosshair; max-height:56vh; width:auto; max-width:100%; height:auto; display:block; margin:0 auto; border-radius:6px;"></canvas>

            <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-top:8px; font-size:11px; color:#475569;">
                <span>⬛ Beton (-25 dB) &nbsp;|&nbsp; 🟦 Bölme (-15/-20 dB) &nbsp;|&nbsp; 🟩 Cam (-10 dB) &nbsp;|&nbsp; Snap: 10 px</span>
                <button onclick="copyStateJSON()" style="padding:5px 12px; border-radius:6px; border:none; background:#059669; color:white; font-weight:bold; font-size:12px; cursor:pointer;">📋 Çizimi Kopyala</button>
            </div>
            <textarea id="exportBox" rows="1" style="width:100%; margin-top:6px; font-family:monospace; font-size:11px; border:1px solid #CBD5E1; border-radius:4px; padding:4px;" placeholder="Çizimi Kopyala butonuna bastıktan sonra buradaki metni kopyalayıp alttaki kutuya yapıştır..."></textarea>
        </div>

        <script>
            const canvas = document.getElementById('cadCanvas');
            const ctx = canvas.getContext('2d');
            let walls = {walls_json};
            let machines = {machines_json};
            let points = {points_json};
            const bgUrl = "{bg_data_url}";
            const bgImg = new Image();
            let bgLoaded = false;

            if (bgUrl) {{
                bgImg.onload = () => {{
                    bgLoaded = true;
                    drawScene();
                }};
                bgImg.src = bgUrl;
            }}

            let currentTool = 'wall';
            let isDrawing = false;
            let startX = 0, startY = 0;
            let currX = 0, currY = 0;
            let historyStack = [];

            function setTool(t) {{
                currentTool = t;
                ['btnWall', 'btnMachine', 'btnPoint'].forEach(id => {{
                    const b = document.getElementById(id);
                    b.style.background = '#F1F5F9';
                    b.style.color = '#1E293B';
                    b.style.borderColor = '#CBD5E1';
                }});
                const activeId = t === 'wall' ? 'btnWall' : (t === 'machine' ? 'btnMachine' : 'btnPoint');
                const activeBtn = document.getElementById(activeId);
                activeBtn.style.background = '#2563EB';
                activeBtn.style.color = 'white';
                activeBtn.style.borderColor = '#2563EB';
            }}

            function getSnappedPos(e) {{
                const rect = canvas.getBoundingClientRect();
                const scaleX = canvas.width / rect.width;
                const scaleY = canvas.height / rect.height;
                const x = Math.round(((e.clientX - rect.left) * scaleX) / 10) * 10;
                const y = Math.round(((e.clientY - rect.top) * scaleY) / 10) * 10;
                return {{ x: Math.max(0, Math.min(900, x)), y: Math.max(0, Math.min(500, y)) }};
            }}

            function drawScene() {{
                ctx.clearRect(0, 0, canvas.width, canvas.height);

                if (bgLoaded) {{
                    ctx.save();
                    ctx.globalAlpha = parseFloat(document.getElementById('bgOpacity').value || '0.88');
                    ctx.drawImage(bgImg, 0, 0, canvas.width, canvas.height);
                    ctx.restore();
                }} else {{
                    for (let x = 0; x <= canvas.width; x += 20) {{
                        ctx.strokeStyle = (x % 100 === 0) ? '#E2E8F0' : '#F1F5F9';
                        ctx.lineWidth = 1;
                        ctx.beginPath(); ctx.moveTo(x, 0); ctx.lineTo(x, canvas.height); ctx.stroke();
                    }}
                    for (let y = 0; y <= canvas.height; y += 20) {{
                        ctx.strokeStyle = (y % 100 === 0) ? '#E2E8F0' : '#F1F5F9';
                        ctx.lineWidth = 1;
                        ctx.beginPath(); ctx.moveTo(0, y); ctx.lineTo(canvas.width, y); ctx.stroke();
                    }}
                }}

                machines.forEach(m => {{
                    ctx.fillStyle = 'rgba(226, 232, 240, 0.85)';
                    ctx.strokeStyle = '#334155';
                    ctx.lineWidth = 1.5;
                    ctx.fillRect(m.x, m.y, m.w, m.h);
                    ctx.strokeRect(m.x, m.y, m.w, m.h);
                    ctx.fillStyle = '#0F172A';
                    ctx.font = 'bold 11px sans-serif';
                    ctx.fillText(m.ad, m.x + 6, m.y + 16);
                }});

                walls.forEach(w => {{
                    ctx.strokeStyle = w.atten >= 22 ? '#0F172A' : (w.atten >= 15 ? '#2563EB' : '#059669');
                    ctx.lineWidth = w.atten >= 22 ? 5 : 3;
                    ctx.beginPath();
                    ctx.moveTo(w.x1, w.y1);
                    ctx.lineTo(w.x2, w.y2);
                    ctx.stroke();
                    const mx = (w.x1 + w.x2) / 2;
                    const my = (w.y1 + w.y2) / 2;
                    ctx.fillStyle = '#1E40AF';
                    ctx.font = '10px monospace';
                    ctx.fillText('-' + w.atten + 'dB', mx + 4, my - 4);
                }});

                points.forEach(p => {{
                    ctx.fillStyle = '#DC2626';
                    ctx.beginPath();
                    ctx.arc(p.X, p.Y, 5.5, 0, Math.PI * 2);
                    ctx.fill();
                    ctx.strokeStyle = '#FFFFFF';
                    ctx.lineWidth = 1.5;
                    ctx.stroke();
                    ctx.fillStyle = '#0F172A';
                    ctx.font = 'bold 11px sans-serif';
                    ctx.fillText(p.Nokta + ' (' + p.dBA + ')', p.X + 8, p.Y + 4);
                }});

                if (isDrawing) {{
                    ctx.save();
                    ctx.setLineDash([5, 4]);
                    if (currentTool === 'wall') {{
                        ctx.strokeStyle = '#DC2626';
                        ctx.lineWidth = 3;
                        ctx.beginPath();
                        ctx.moveTo(startX, startY);
                        ctx.lineTo(currX, currY);
                        ctx.stroke();
                    }} else if (currentTool === 'machine') {{
                        ctx.strokeStyle = '#2563EB';
                        ctx.fillStyle = 'rgba(37, 99, 235, 0.12)';
                        ctx.lineWidth = 2;
                        const rx = Math.min(startX, currX);
                        const ry = Math.min(startY, currY);
                        const rw = Math.abs(currX - startX);
                        const rh = Math.abs(currY - startY);
                        ctx.fillRect(rx, ry, rw, rh);
                        ctx.strokeRect(rx, ry, rw, rh);
                    }}
                    ctx.restore();
                }}
            }}

            canvas.addEventListener('mousedown', (e) => {{
                const pos = getSnappedPos(e);
                if (currentTool === 'point') {{
                    const defaultName = 'N' + (points.length + 1);
                    const pName = prompt('Ölçüm Noktası Adı:', defaultName);
                    if (!pName) return;
                    const pVal = prompt(pName + ' için ölçülen dBA değeri:', '82.0');
                    const dbNum = parseFloat(pVal);
                    if (!isNaN(dbNum)) {{
                        points.push({{ Nokta: pName, X: pos.x, Y: pos.y, dBA: dbNum }});
                        historyStack.push('point');
                        drawScene();
                        updateExportText();
                    }}
                    return;
                }}
                isDrawing = true;
                startX = pos.x;
                startY = pos.y;
                currX = pos.x;
                currY = pos.y;
            }});

            canvas.addEventListener('mousemove', (e) => {{
                const pos = getSnappedPos(e);
                let tx = pos.x, ty = pos.y;
                if (isDrawing && currentTool === 'wall' && document.getElementById('orthoMode').checked) {{
                    if (Math.abs(tx - startX) >= Math.abs(ty - startY)) {{
                        ty = startY;
                    }} else {{
                        tx = startX;
                    }}
                }}
                currX = tx;
                currY = ty;
                document.getElementById('coordInfo').innerText = `X: ${{tx}}, Y: ${{ty}}`;
                if (isDrawing) drawScene();
            }});

            canvas.addEventListener('mouseup', () => {{
                if (!isDrawing) return;
                isDrawing = false;

                if (currentTool === 'wall') {{
                    if (startX !== currX || startY !== currY) {{
                        const sel = document.getElementById('wallType');
                        const atten = parseInt(sel.value);
                        const tip = sel.options[sel.selectedIndex].text.split(' (')[0];
                        walls.push({{ x1: startX, y1: startY, x2: currX, y2: currY, tip: tip, atten: atten }});
                        historyStack.push('wall');
                    }}
                }} else if (currentTool === 'machine') {{
                    const rx = Math.min(startX, currX);
                    const ry = Math.min(startY, currY);
                    const rw = Math.abs(currX - startX);
                    const rh = Math.abs(currY - startY);
                    if (rw >= 20 && rh >= 20) {{
                        const mName = prompt('Makine / Ekipman Adı:', 'Makine ' + (machines.length + 1));
                        if (mName) {{
                            machines.push({{ x: rx, y: ry, w: rw, h: rh, ad: mName }});
                            historyStack.push('machine');
                        }}
                    }}
                }}
                drawScene();
                updateExportText();
            }});

            function undoLast() {{
                const last = historyStack.pop();
                if (last === 'wall') walls.pop();
                else if (last === 'machine') machines.pop();
                else if (last === 'point') points.pop();
                else if (walls.length > 0) walls.pop();
                drawScene();
                updateExportText();
            }}

            function clearAll() {{
                if (confirm('Tüm duvarlar, makineler ve noktalar silinsin mi?')) {{
                    walls = [];
                    machines = [];
                    points = [];
                    historyStack = [];
                    drawScene();
                    updateExportText();
                }}
            }}

            function updateExportText() {{
                const payload = JSON.stringify({{ walls: walls, machines: machines, points: points }});
                document.getElementById('exportBox').value = payload;
            }}

            function copyStateJSON() {{
                updateExportText();
                const box = document.getElementById('exportBox');
                box.select();
                document.execCommand('copy');
                alert('Çizim verisi panoya kopyalandı! Şimdi alttaki kutuya yapıştırıp Kaydet butonuna basın.');
            }}

            drawScene();
            updateExportText();
        </script>
        """

        components.html(cad_editor_html, height=580)

        col_sync1, col_sync2 = st.columns([3, 1])
        with col_sync1:
            pasted_json = st.text_input(
                "Kopyaladığınız Çizim Verisini Buraya Yapıştırın (Ctrl + V):",
                placeholder='{"walls": [...], "machines": [...], "points": [...]}',
                key="gh_pasted_json"
            )
        with col_sync2:
            st.write("")
            st.write("")
            if st.button("✅ Çizimi Sisteme Kaydet", use_container_width=True, key="gh_save_btn"):
                if pasted_json.strip():
                    try:
                        data = json.loads(pasted_json)
                        st.session_state.gh_walls = data.get("walls", [])
                        st.session_state.gh_machines = data.get("machines", [])
                        st.session_state.gh_points = data.get("points", [])
                        st.success("Çizim, makineler ve ölçüm noktaları kaydedildi!")
                    except Exception as err:
                        st.error(f"Veri okunamadı: {err}")
                else:
                    st.warning("Önce yukarıdaki yeşil 'Çizimi Kopyala' butonuna basıp veriyi bu kutuya yapıştırın.")

    with gh_tab2:
        st.markdown("**Ölçüm Noktaları**")
        ed_pts = st.data_editor(pd.DataFrame(st.session_state.gh_points), num_rows="dynamic", use_container_width=True, key="gh_pts_ed")
        st.session_state.gh_points = ed_pts.to_dict("records")

        col_t1, col_t2 = st.columns(2)
        with col_t1:
            st.markdown("**Duvar ve Ses Yalıtım Listesi**")
            ed_w = st.data_editor(pd.DataFrame(st.session_state.gh_walls), num_rows="dynamic", use_container_width=True, key="gh_w_ed")
            st.session_state.gh_walls = ed_w.to_dict("records")
        with col_t2:
            st.markdown("**Makine Yerleşimleri**")
            ed_m = st.data_editor(pd.DataFrame(st.session_state.gh_machines), num_rows="dynamic", use_container_width=True, key="gh_m_ed")
            st.session_state.gh_machines = ed_m.to_dict("records")

    with gh_tab3:
        df = pd.DataFrame(st.session_state.gh_points).dropna(subset=["X", "Y", "dBA"])
        if len(df) < 3:
            st.warning("Harita oluşturmak için en az 3 ölçüm noktası gereklidir.")
        else:
            col_set, col_view = st.columns([1, 3])
            with col_set:
                power = st.slider("Yayılım Keskinliği (IDW)", 1.5, 4.0, 2.8, 0.1, key="gh_power")
                alpha = st.slider("Renk Yoğunluğu", 0.35, 0.90, 0.72, 0.05, key="gh_alpha")
                use_walls = st.checkbox("Duvar Ses Yalıtımını Hesaba Kat", value=True, key="gh_use_walls")
                mask_outside_walls = st.checkbox("Dış Duvar Dışını Temizle / Dış Ortama İndir", value=True, key="gh_mask_out")
                ambient_db = st.number_input("Dış Ortam Tabanı (dBA)", 40, 75, 55, key="gh_amb")
                min_db = st.number_input("Skala Alt Sınır (dBA)", 50, 75, 65, key="gh_min_db")
                max_db = st.number_input("Skala Üst Sınır (dBA)", 85, 110, 90, key="gh_max_db")
                show_val = st.checkbox("Etiketlerde dBA yazsın", value=True, key="gh_show_val")

            w, h = 900, 500
            cad_img = _render_cad_plan(w, h, st.session_state.gh_walls, st.session_state.gh_machines, st.session_state.gh_bg_uploaded)

            res_x, res_y = 200, 112
            gx = np.linspace(0, w, res_x)
            gy = np.linspace(0, h, res_y)
            GX, GY = np.meshgrid(gx, gy)

            num = np.zeros_like(GX)
            den = np.zeros_like(GX)
            walls_list = st.session_state.gh_walls if use_walls else []

            for _, r in df.iterrows():
                xi, yi, dbi = float(r["X"]), float(r["Y"]), float(r["dBA"])
                dist = np.sqrt((GX - xi) ** 2 + (GY - yi) ** 2) + 1e-6
                wi = 1.0 / (dist ** power)

                wall_loss = np.zeros_like(GX)
                if walls_list:
                    for iy in range(res_y):
                        for ix in range(res_x):
                            px, py = GX[iy, ix], GY[iy, ix]
                            loss = 0.0
                            for wl in walls_list:
                                if _segments_intersect(xi, yi, px, py, wl["x1"], wl["y1"], wl["x2"], wl["y2"]):
                                    loss += float(wl["atten"])
                            wall_loss[iy, ix] = loss

                eff_db = np.maximum(float(ambient_db), dbi - wall_loss)
                eff_energy = 10.0 ** (eff_db / 10.0)
                num += wi * eff_energy
                den += wi

            Z = 10.0 * np.log10(num / den)

            if mask_outside_walls and st.session_state.gh_walls:
                xs = [wl["x1"] for wl in st.session_state.gh_walls] + [wl["x2"] for wl in st.session_state.gh_walls]
                ys = [wl["y1"] for wl in st.session_state.gh_walls] + [wl["y2"] for wl in st.session_state.gh_walls]
                min_x, max_x = min(xs), max(xs)
                min_y, max_y = min(ys), max(ys)

                outside = (GX < min_x) | (GX > max_x) | (GY < min_y) | (GY > max_y)
                Z = np.where(outside, float(ambient_db), Z)

            Z = np.clip(Z, min_db, max_db)

            acoustic_cmap = LinearSegmentedColormap.from_list(
                "acoustic_vivid",
                ["#16A34A", "#84CC16", "#FACC15", "#F97316", "#DC2626"],
                N=256
            )

            plt.rcParams["font.sans-serif"] = "DejaVu Sans"
            fig, ax = plt.subplots(figsize=(12, 6.6), dpi=180)
            fig.patch.set_facecolor("white")

            ax.imshow(cad_img, extent=[0, w, h, 0], alpha=0.92)
            levels = np.linspace(min_db, max_db, 48)
            cf = ax.contourf(GX, GY, Z, levels=levels, cmap=acoustic_cmap, alpha=alpha)

            contour_levels = [c for c in [75, 80, 85, 87] if min_db < c < max_db]
            if contour_levels:
                cs = ax.contour(GX, GY, Z, levels=contour_levels, colors="#111827", linewidths=1.1, linestyles="-", alpha=0.8)
                ax.clabel(cs, inline=True, fontsize=7.5, fmt="%d dBA")

            ax.scatter(df["X"].astype(float), df["Y"].astype(float), s=44, facecolor="#111827", edgecolor="white", linewidth=1.2, zorder=6)

            for _, r in df.iterrows():
                px, py = float(r["X"]), float(r["Y"])
                dx = 8 if px < w * 0.82 else -48
                dy = -8 if py > h * 0.16 else 14
                lbl = f"{r['Nokta']} ({float(r['dBA']):.1f})" if show_val else str(r["Nokta"])
                ax.annotate(
                    lbl,
                    xy=(px, py),
                    xytext=(dx, dy),
                    textcoords="offset points",
                    fontsize=7.2,
                    fontweight="bold",
                    color="#0F172A",
                    bbox=dict(
                        boxstyle="round,pad=0.14",
                        facecolor="#FFFFFF",
                        edgecolor="none",
                        alpha=0.40
                    ),
                    zorder=7
                )

            cbar = plt.colorbar(cf, ax=ax, fraction=0.026, pad=0.02, ticks=np.linspace(min_db, max_db, 6))
            cbar.ax.tick_params(labelsize=8)
            cbar.set_label("Gürültü Seviyesi (dBA)", fontsize=9, fontweight="bold")
            ax.set_xlim(0, w)
            ax.set_ylim(h, 0)
            ax.axis("off")

            buf = io.BytesIO()
            fig.savefig(buf, format="png", bbox_inches="tight", dpi=220, facecolor="white")
            buf.seek(0)
            st.session_state.gh_map_png = buf.getvalue()
            plt.close(fig)

            with col_view:
                st.pyplot(fig)
                st.download_button(
                    "🖼️ Haritayı PNG İndir",
                    data=st.session_state.gh_map_png,
                    file_name="akustik_gurultu_haritasi.png",
                    mime="image/png",
                    key="gh_dl_png"
                )

    with gh_tab4:
        if "gh_map_png" not in st.session_state:
            st.warning("Önce 'Gürültü Haritası' sekmesinde haritayı oluşturun.")
        else:
            c_f1, c_f2, c_f3 = st.columns(3)
            firma_adi = c_f1.text_input("İşletme Adı:", "Örnek Sanayi A.Ş.", key="gh_firma")
            bolum_adi = c_f2.text_input("Bölüm / Atölye:", "Üretim Holü", key="gh_bolum")
            olcum_tarihi = c_f3.date_input("Ölçüm Tarihi:", key="gh_tarih")

            if st.button("📄 Raporu Oluştur (.docx)", key="gh_make_docx"):
                doc = Document()
                doc.add_heading("İŞ YERİ İÇİ GÜRÜLTÜ HARİTASI VE AKUSTİK DEĞERLENDİRME RAPORU", level=1)
                doc.add_paragraph(f"İşletme Adı: {firma_adi}\nBölüm: {bolum_adi}\nÖlçüm Tarihi: {olcum_tarihi}")

                doc.add_heading("1. Akustik Gürültü Dağılım Haritası", level=2)
                doc.add_picture(io.BytesIO(st.session_state.gh_map_png), width=Inches(6.4))

                doc.add_heading("2. Ölçüm Sonuçları ve Mevzuat Değerlendirmesi", level=2)
                df = pd.DataFrame(st.session_state.gh_points)
                table = doc.add_table(rows=1, cols=4)
                table.style = "Table Grid"
                hdr = table.rows[0].cells
                hdr[0].text, hdr[1].text, hdr[2].text, hdr[3].text = "Nokta", "Koordinat (X,Y)", "Ölçüm (dBA)", "Mevzuat Değerlendirmesi"

                for _, r in df.iterrows():
                    row_cells = table.add_row().cells
                    row_cells[0].text = str(r["Nokta"])
                    row_cells[1].text = f"({r['X']}, {r['Y']})"
                    db_val = float(r["dBA"])
                    row_cells[2].text = f"{db_val:.1f}"
                    if db_val >= 87:
                        durum = "Sınır değer (87 dBA) aşılmış — Acil teknik önlem ve KKD zorunlu"
                    elif db_val >= 85:
                        durum = "En yüksek eylem değeri (85 dBA) aşılmış — KKD kullanımı zorunlu"
                    elif db_val >= 80:
                        durum = "En düşük eylem değeri (80 dBA) aşılmış — KKD hazır bulundurulmalı"
                    else:
                        durum = "Eylem değerlerinin altında (Güvenli bölge)"
                    row_cells[3].text = durum

                doc_buf = io.BytesIO()
                doc.save(doc_buf)
                doc_buf.seek(0)

                st.download_button(
                    label="⬇️ Word Raporunu İndir (.docx)",
                    data=doc_buf,
                    file_name=f"{firma_adi.replace(' ', '_')}_Akustik_Gurultu_Raporu.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="gh_dl_docx"
                )
