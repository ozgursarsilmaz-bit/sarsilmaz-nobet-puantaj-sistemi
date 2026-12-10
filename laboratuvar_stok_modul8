"""Bağımsız 8. modül: Android JSON uyumlu laboratuvar stok yönetimi."""
import copy
import datetime as dt
import io
import json
import math
import pandas as pd
import streamlit as st

DEPARTMENTS = ['Seroloji Cihaz', 'Seroloji', 'Parazitoloji', 'Kültür']

def _num(value, default=0):
    try:
        return float(value) if value is not None else default
    except (TypeError, ValueError):
        return default

def _count(item):
    entries = item.get('expiryEntries') or []
    entered = [e for e in entries if e.get('qty') is not None and str(e.get('qty')).strip() != '']
    return sum(_num(e.get('qty')) for e in entered) if entered else _num(item.get('boxes'))

def _order(item):
    boxes = _count(item)
    pack = _num(item.get('pack'))
    avg = _num(item.get('avg'))
    months = boxes * pack / avg if avg > 0 else None
    # Tahmin: üç aylık hedef stok; Android'in özel sipariş formülünü değiştirmez.
    suggested = max(0, math.ceil((3 * avg - boxes * pack) / pack)) if pack > 0 and avg > 0 else 0
    return months, suggested

def _rows(data):
    rows = []
    for i, item in enumerate(data):
        months, suggested = _order(item)
        rows.append({'Sıra': i+1, 'Birim': item.get('department',''), 'Malzeme': item.get('name',''),
                     'Stok (kutu)': _count(item), 'Kutu içi test': _num(item.get('pack')),
                     'Toplam test': _count(item)*_num(item.get('pack')),
                     'Aylık tüketim (test)': _num(item.get('avg')),
                     'Yeterlilik (ay)': round(months, 1) if months is not None else None,
                     'Önerilen sipariş (kutu)': suggested,
                     'Önerilen sipariş (test)': suggested * _num(item.get('pack'))})
    return rows

def _excel(data, archives):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        pd.DataFrame(_rows(data)).to_excel(writer, sheet_name='Stok Özeti', index=False)
        pd.DataFrame([r for r in _rows(data) if r['Önerilen sipariş (kutu)'] > 0]).to_excel(writer, sheet_name='Sipariş Önerileri', index=False)
        expiry = [{'Birim': d.get('department',''), 'Malzeme': d.get('name',''),
                   'Miat': e.get('date',''), 'Kutu': e.get('qty')}
                  for d in data for e in (d.get('expiryEntries') or [])]
        pd.DataFrame(expiry, columns=['Birim','Malzeme','Miat','Kutu']).to_excel(writer, sheet_name='Miatlar', index=False)
        pd.DataFrame([{'Arşiv': i+1, 'Veri': json.dumps(a, ensure_ascii=False)} for i,a in enumerate(archives)]).to_excel(writer, sheet_name='Arşiv', index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = 'A2'
            ws.sheet_view.showGridLines = False
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                letter = col[0].column_letter
                ws.column_dimensions[letter].width = min(55, max(14, max(len(str(c.value or '')) for c in col[:200]) + 2))
    return output.getvalue()

def ekran():
    st.title('📦 8. Laboratuvar Stok Takip')
    st.caption('Android JSON yedeği ile çalışan bağımsız stok modülü. Giriş birimi: kutu.')
    upload = st.file_uploader('Android stok JSON yedeğini yükleyin', type=['json'], key='stok8_json')
    if upload is not None:
        signature = (upload.name, upload.size, upload.getvalue())
        if st.session_state.get('stok8_signature') != signature:
            try:
                payload = json.loads(upload.getvalue().decode('utf-8-sig'))
                if not isinstance(payload, dict) or not isinstance(payload.get('data'), list):
                    raise ValueError('JSON içinde data listesi bulunamadı.')
                st.session_state['stok8_payload'] = payload
                st.session_state['stok8_signature'] = signature
                st.session_state['stok8_selected'] = 0
                st.success(f"{len(payload['data'])} malzeme yüklendi.")
            except (ValueError, UnicodeError) as exc:
                st.error(f'Yedek okunamadı: {exc}')
    if 'stok8_payload' not in st.session_state:
        st.info('Başlamak için Android uygulamasından alınan JSON yedeğini yükleyin.')
        return
    payload = st.session_state['stok8_payload']
    data = payload['data']
    tabs = st.tabs(['📋 Stok Özeti', '✏️ Malzeme ve Miat', '🛒 Sipariş', '🗂️ Arşiv', '📥 Dışa Aktar'])
    with tabs[0]:
        dept = st.selectbox('Birim filtresi', ['Tümü'] + list(dict.fromkeys(DEPARTMENTS + [str(d.get('department','')) for d in data if d.get('department') not in DEPARTMENTS])), key='stok8_dept')
        search = st.text_input('Malzeme ara', key='stok8_search')
        filtered = [r for r in _rows(data) if (dept == 'Tümü' or r['Birim'] == dept) and search.casefold() in r['Malzeme'].casefold()]
        st.dataframe(pd.DataFrame(filtered), use_container_width=True, hide_index=True)
        st.caption('Yeterlilik ve öneri, aylık tüketim ve kutu içi test bilgisi üzerinden hesaplanır. Sipariş önerisi 3 aylık hedef stok varsayımıdır.')
    with tabs[1]:
        if not data:
            st.info('Yedekte malzeme bulunmuyor.')
        else:
            idx = st.selectbox('Malzeme seçin', range(len(data)), format_func=lambda i: f"{data[i].get('department','')} — {data[i].get('name','')}", key='stok8_item')
            item = data[idx]
            with st.form(f'stok8_edit_{idx}'):
                st.markdown(f"**{item.get('name','')}**")
                boxes = st.number_input('Toplam kutu (miat bazlı miktar girilmediyse)', min_value=0, value=int(_num(item.get('boxes'))), step=1)
                pack = st.number_input('Kutu içi test sayısı', min_value=0, value=int(_num(item.get('pack'))), step=1)
                avg = st.number_input('Aylık ortalama tüketim (test)', min_value=0.0, value=float(_num(item.get('avg'))), step=1.0)
                original_entries = item.get('expiryEntries') or []
                entry_df = pd.DataFrame([{'Miat (YYYY-AA-GG)': e.get('date') or '', 'Kutu': e.get('qty')} for e in original_entries], columns=['Miat (YYYY-AA-GG)','Kutu'])
                st.caption('Miatlara kutu sayısı girilirse toplam stok bu miktarlardan hesaplanır. Boş kutu hücresi mevcut toplam kutuyu kullanır.')
                edited = st.data_editor(entry_df, num_rows='dynamic', use_container_width=True, hide_index=True, key=f'stok8_exp_{idx}')
                saved = st.form_submit_button('Değişiklikleri kaydet', type='primary')
            if saved:
                try:
                    entries = []
                    for _, row in edited.iterrows():
                        date = str(row['Miat (YYYY-AA-GG)']).strip()
                        if not date or date.lower() == 'nan':
                            continue
                        dt.date.fromisoformat(date)
                        q = row['Kutu']
                        qty = None if pd.isna(q) or str(q).strip() == '' else int(float(q))
                        if qty is not None and qty < 0:
                            raise ValueError('Kutu sayısı negatif olamaz.')
                        entries.append({'date':date, 'qty':qty})
                    item['boxes'] = boxes
                    item['pack'] = pack
                    item['avg'] = avg
                    item['expiryEntries'] = entries
                    if entries:
                        item['expiry'] = min(e['date'] for e in entries)
                    # Android eski toplam kutu alanını da güncel tut.
                    if any(e['qty'] is not None for e in entries):
                        item['boxes'] = int(_count(item))
                    item['date'] = dt.date.today().isoformat()
                    st.success('Malzeme kaydedildi. Güncel JSON yedeğini Dışa Aktar sekmesinden indirebilirsiniz.')
                except (ValueError, TypeError) as exc:
                    st.error(f'Kaydedilemedi: {exc}')
    with tabs[2]:
        st.dataframe(pd.DataFrame([r for r in _rows(data) if r['Önerilen sipariş (kutu)'] > 0]), use_container_width=True, hide_index=True)
        st.caption('Bu hesaplama yalnızca taslak öneridir; Android uygulamasındaki sipariş mantığının birebir eşdeğeri olduğu doğrulanmadı.')
    with tabs[3]:
        archives = payload.get('archives') or []
        st.write(f'Yedekte **{len(archives)}** arşiv kaydı var.')
        if archives:
            st.json(archives, expanded=False)
        st.warning('Mevcut Android arşiv formatını korumak için bu modülde yeni arşiv oluşturma henüz etkin değil.')
    with tabs[4]:
        export = copy.deepcopy(payload)
        st.download_button('📥 Android uyumlu JSON yedeğini indir', json.dumps(export, ensure_ascii=False, indent=2).encode('utf-8'), file_name='laboratuvar-stok-yedek-guncel.json', mime='application/json', key='stok8_json_out')
        st.download_button('📊 Excel raporunu indir', _excel(data, payload.get('archives') or []), file_name='Laboratuvar_Stok_Raporu.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='stok8_xlsx_out')
        st.caption('JSON dosyasında Android yedeğinin diğer alanları ve arşivleri korunur.')
