"""Bağımsız 8. modül: Android JSON uyumlu laboratuvar stok yönetimi."""
import copy
import datetime as dt
import io
import json
import math

import pandas as pd
import streamlit as st

DEPARTMENTS = ['Seroloji Cihaz', 'Seroloji', 'Parazitoloji', 'Kültür']


def _num(v, default=0):
    try:
        n = float(v)
        return n if math.isfinite(n) else default
    except (TypeError, ValueError):
        return default


def _count(item):
    entries = item.get('expiryEntries') or []
    quantities = [e.get('qty') for e in entries if e.get('qty') is not None and str(e.get('qty')).strip()]
    return sum(_num(q) for q in quantities) if quantities else _num(item.get('boxes'))


def _dates(item):
    dates = [str(e.get('date') or '').strip() for e in (item.get('expiryEntries') or [])]
    dates = [d for d in dates if d]
    if not dates and item.get('expiry'):
        dates = [str(item['expiry'])]
    return ', '.join(dict.fromkeys(dates))


def _months(item):
    avg = _num(item.get('avg'))
    return _count(item) * _num(item.get('pack')) / avg if avg > 0 else None


def _order(item, target):
    pack, avg = _num(item.get('pack')), _num(item.get('avg'))
    return max(0, math.ceil((target * avg - _count(item) * pack) / pack)) if pack > 0 and avg > 0 else 0


def _rows(data):
    out = []
    for i, item in enumerate(data):
        months = _months(item)
        out.append({'Sıra': i + 1, 'Birim': item.get('department', ''), 'Malzeme': item.get('name', ''),
                    'Stok (kutu)': int(_count(item)), 'Kutu içi test': int(_num(item.get('pack'))),
                    'Toplam test': int(_count(item) * _num(item.get('pack'))), 'Miyad': _dates(item),
                    'Aylık tüketim (test)': _num(item.get('avg')),
                    'Yeterlilik (ay)': round(months, 2) if months is not None else None})
    return out


def _adjust_entries(item, total):
    """Toplam değiştiğinde miat dağılımını mümkün olduğunca koru."""
    entries = copy.deepcopy(item.get('expiryEntries') or [])
    valid = [e for e in entries if e.get('date')]
    if not valid:
        item['boxes'] = total
        return
    if len(valid) == 1:
        valid[0]['qty'] = total
    else:
        # Belirsiz miat dağılımı varsa toplamı keyfi bir tarihe dağıtma.
        known = [e for e in valid if e.get('qty') is not None]
        if len(known) != len(valid):
            raise ValueError('Birden fazla miat için önce tüm miatların kutu miktarlarını doldurun.')
        old_total = sum(int(_num(e['qty'])) for e in valid)
        delta = total - old_total
        if delta >= 0:
            valid[0]['qty'] = int(_num(valid[0]['qty'])) + delta
        else:
            remainder = -delta
            for e in valid:
                take = min(int(_num(e['qty'])), remainder)
                e['qty'] = int(_num(e['qty'])) - take
                remainder -= take
    item['expiryEntries'] = valid
    item['boxes'] = total


def _set_dates(item, text):
    dates = [s.strip() for s in str(text or '').split(',') if s.strip()]
    for d in dates:
        dt.date.fromisoformat(d)
    if len(dates) != len(set(dates)):
        raise ValueError('Aynı miat tarihi iki kez girilemez.')
    old = {e.get('date'): e.get('qty') for e in item.get('expiryEntries') or []}
    if not dates:
        item['expiryEntries'] = []
        item['expiry'] = ''
    else:
        if len(dates) > 1 and any(d not in old for d in dates):
            raise ValueError('Yeni birden fazla miat eklemek için aşağıdaki Miat Detayı düzenleyicisini kullanın.')
        item['expiryEntries'] = [{'date': d, 'qty': old.get(d)} for d in dates]
        item['expiry'] = min(dates)


def _save_table(data, old_rows, edited):
    pending = copy.deepcopy(data)
    for i, row in edited.iterrows():
        previous = old_rows[i]
        item = pending[i]
        name = str(row['Malzeme Adı']).strip()
        if not name:
            raise ValueError(f'{i + 1}. satır: Malzeme adı boş olamaz.')
        boxes, pack = _num(row['Toplam Kutu'], -1), _num(row['Kutu İçi Test Sayısı'], -1)
        avg = _num(row['Aylık Ortalama Tüketim'], -1)
        suff = _num(row['Yeterlilik (ay)'], -1)
        if any(x < 0 for x in (boxes, pack, avg, suff)):
            raise ValueError(f'{name}: Negatif değer girilemez.')
        if boxes != int(boxes) or pack != int(pack):
            raise ValueError(f'{name}: Kutu ve kutu içi test tam sayı olmalı.')
        item['name'] = name
        dates_changed = str(row['Miat']) != str(previous['Miat'])
        boxes_changed = boxes != previous['Toplam Kutu']
        if dates_changed:
            _set_dates(item, row['Miat'])
        if boxes_changed:
            _adjust_entries(item, int(boxes))
        item['pack'] = int(pack)
        suff_changed = False  # Yeterlilik hesaplanan, salt okunur alandır.
        avg_changed = abs(avg - previous['Aylık Ortalama Tüketim']) > 0.001
        if suff_changed and not avg_changed:
            if suff == 0 and boxes * pack > 0:
                raise ValueError(f'{name}: Stok varken yeterlilik 0 ay olarak girilemez.')
            item['avg'] = round(boxes * pack / suff, 4) if suff > 0 else 0
        else:
            item['avg'] = avg
        if any((name != previous['Malzeme Adı'], dates_changed, boxes_changed,
                pack != previous['Kutu İçi Test Sayısı'], avg_changed, suff_changed)):
            item['date'] = dt.date.today().isoformat()
    data[:] = pending


def _edit_rows(data, dept):
    result = []
    for i, item in enumerate(data):
        if dept != 'Tümü' and item.get('department') != dept:
            continue
        result.append({'_idx': i, 'Malzeme Adı': item.get('name', ''),
                       'Toplam Kutu': int(_count(item)), 'Kutu İçi Test Sayısı': int(_num(item.get('pack'))),
                       'Toplam Test': int(_count(item) * _num(item.get('pack'))),
                       'Miat': _dates(item), 'Aylık Ortalama Tüketim': _num(item.get('avg')),
                       'Yeterlilik (ay)': round(_months(item), 2) if _months(item) is not None else 0.0})
    return result


def _excel(data, archives, target):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        pd.DataFrame(_rows(data)).to_excel(writer, sheet_name='Stok Özeti', index=False)
        orders = _order_rows(data, target)
        pd.DataFrame(orders).to_excel(writer, sheet_name='Sipariş Önerileri', index=False)
        expiry = [{'Birim': d.get('department', ''), 'Malzeme': d.get('name', ''),
                   'Miat': e.get('date', ''), 'Kutu': e.get('qty')}
                  for d in data for e in (d.get('expiryEntries') or [])]
        pd.DataFrame(expiry, columns=['Birim', 'Malzeme', 'Miat', 'Kutu']).to_excel(writer, sheet_name='Miatlar', index=False)
        pd.DataFrame([{'Dönem': a.get('period', ''), 'Kayıt Tarihi': a.get('created', ''),
                       'Malzeme Sayısı': len(a.get('data') or [])} for a in archives]).to_excel(writer, sheet_name='Arşiv Listesi', index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = 'A2'
            ws.sheet_view.showGridLines = False
            ws.auto_filter.ref = ws.dimensions
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.print_options.horizontalCentered = True
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(55, max(14, max(len(str(c.value or '')) for c in col[:200]) + 2))
    return output.getvalue()


def _order_rows(data, target):
    return [{'Birim': d.get('department', ''), 'Malzeme': d.get('name', ''),
             'Mevcut Stok (kutu)': int(_count(d)), 'Mevcut Stok (test)': int(_count(d) * _num(d.get('pack'))),
             'Aylık Tüketim (test)': _num(d.get('avg')), 'Hedef (ay)': target,
             'Önerilen Sipariş (kutu)': _order(d, target),
             'Önerilen Sipariş (test)': int(_order(d, target) * _num(d.get('pack')))}
            for d in data if _order(d, target) > 0]


def _expiry_alerts(data):
    today = dt.date.today()
    soon = today + dt.timedelta(days=90)
    expired, approaching = [], []
    for item in data:
        for value in _dates(item).split(', '):
            if not value:
                continue
            try:
                day = dt.date.fromisoformat(value)
            except ValueError:
                continue
            label = f"{item.get('name', '')} ({value})"
            if day < today:
                expired.append(label)
            elif day <= soon:
                approaching.append(label)
    return expired, approaching


def ekran():
    st.title('📦 8. Laboratuvar Stok Takip')
    st.caption('Android JSON yedeğiyle çalışan bağımsız stok modülü. Tüm stok miktarları kutu cinsindendir.')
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
                st.success(f"{len(payload['data'])} malzeme yüklendi.")
            except (ValueError, UnicodeError) as exc:
                st.error(f'Yedek okunamadı: {exc}')
    if 'stok8_payload' not in st.session_state:
        st.info('Başlamak için Android uygulamasından alınan JSON yedeğini yükleyin.')
        return
    payload = st.session_state['stok8_payload']
    data = payload['data']
    departments = ['Tümü'] + list(dict.fromkeys(DEPARTMENTS + [str(d.get('department', '')) for d in data if d.get('department') not in DEPARTMENTS]))
    tabs = st.tabs(['📋 Stok Özeti', '✏️ Malzeme ve Miat', '🛒 Sipariş', '🗂️ Arşiv', '📥 Dışa Aktar'])
    with tabs[0]:
        dept = st.selectbox('Birim filtresi', departments, key='stok8_dept')
        search = st.text_input('Malzeme ara', key='stok8_search')
        rows = [r for r in _rows(data) if (dept == 'Tümü' or r['Birim'] == dept) and search.casefold() in r['Malzeme'].casefold()]
        st.dataframe(pd.DataFrame(rows, columns=['Sıra', 'Birim', 'Malzeme', 'Stok (kutu)', 'Kutu içi test', 'Toplam test', 'Miyad', 'Aylık tüketim (test)', 'Yeterlilik (ay)']), use_container_width=True, hide_index=True)
        expired, approaching = _expiry_alerts([d for d in data if dept == 'Tümü' or d.get('department') == dept])
        if expired:
            with st.expander(f'🔴 Miadı geçmiş: {len(expired)} kayıt'):
                st.write('\n'.join(f'- {s}' for s in expired))
        if approaching:
            with st.expander(f'🟠 90 gün içinde miadı dolacak: {len(approaching)} kayıt'):
                st.write('\n'.join(f'- {s}' for s in approaching))
    with tabs[1]:
        dept_edit = st.selectbox('Önce birim seçin', departments, key='stok8_edit_dept')
        rows = _edit_rows(data, dept_edit)
        if not rows:
            st.info('Bu birimde malzeme bulunmuyor.')
        else:
            st.caption('Toplam Test ve Yeterlilik (ay) otomatik hesaplanır. Diğer alanlardaki değişiklikler hücre düzenlemesi tamamlanınca hemen uygulanır. Miat tarihini aşağıdaki takvimden seçebilirsiniz.')
            frame = pd.DataFrame([{k: v for k, v in r.items() if k != '_idx'} for r in rows])
            editor_key = f'stok8_table_{dept_edit}'

            def _apply_editor_changes():
                changes = st.session_state.get(editor_key, {}).get('edited_rows', {})
                if not changes:
                    return
                current = _edit_rows(data, dept_edit)
                modified = pd.DataFrame([{k: v for k, v in r.items() if k != '_idx'} for r in current])
                for row_index, changed_fields in changes.items():
                    for field, value in changed_fields.items():
                        if field not in ('Toplam Test', 'Yeterlilik (ay)', 'Miat'):
                            modified.at[int(row_index), field] = value
                subset = [copy.deepcopy(data[r['_idx']]) for r in current]
                try:
                    _save_table(subset, current, modified)
                except (ValueError, TypeError) as exc:
                    st.session_state['stok8_edit_error'] = str(exc)
                    return
                for j, r in enumerate(current):
                    data[r['_idx']] = subset[j]
                st.session_state.pop('stok8_edit_error', None)
                # Editörün bekleyen değişiklikleri yeniden uygulanmasın.
                st.session_state['stok8_editor_revision'] = st.session_state.get('stok8_editor_revision', 0) + 1

            editor_key = f"stok8_table_{dept_edit}_{st.session_state.get('stok8_editor_revision', 0)}"
            st.data_editor(frame, use_container_width=True, hide_index=True, num_rows='fixed',
                           key=editor_key, on_change=_apply_editor_changes,
                           disabled=['Toplam Test', 'Yeterlilik (ay)', 'Miat'],
                           column_config={'Malzeme Adı': st.column_config.TextColumn(required=True),
                                          'Toplam Kutu': st.column_config.NumberColumn(min_value=0, step=1),
                                          'Kutu İçi Test Sayısı': st.column_config.NumberColumn(min_value=0, step=1),
                                          'Toplam Test': st.column_config.NumberColumn(format='%d'),
                                          'Miat': st.column_config.TextColumn(help='Tarih seçimi aşağıdadır.'),
                                          'Aylık Ortalama Tüketim': st.column_config.NumberColumn(min_value=0),
                                          'Yeterlilik (ay)': st.column_config.NumberColumn(format='%.2f')})
            if st.session_state.get('stok8_edit_error'):
                st.error(st.session_state['stok8_edit_error'])
            st.caption('Değişiklikler otomatik uygulanır. Kalıcı JSON dosyanızı Dışa Aktar sekmesinden indirin.')

            with st.expander('📅 Miat tarihini takvimden seç / değiştir'):
                indices_for_date = [r['_idx'] for r in rows]
                selected_idx = st.selectbox('Malzeme seç', indices_for_date,
                                            format_func=lambda i: data[i].get('name', ''), key='stok8_date_item')
                date_item = data[selected_idx]
                existing_dates = [e.get('date') for e in date_item.get('expiryEntries') or [] if e.get('date')]
                if not existing_dates and date_item.get('expiry'):
                    existing_dates = [date_item['expiry']]
                selected_existing = st.selectbox('Düzenlenecek miat', ['Yeni miat ekle'] + existing_dates,
                                                  key=f'stok8_date_existing_{selected_idx}')
                try:
                    default_date = dt.date.fromisoformat(selected_existing) if selected_existing != 'Yeni miat ekle' else dt.date.today()
                except ValueError:
                    default_date = dt.date.today()
                chosen_date = st.date_input('Miat (gün / ay / yıl)', value=default_date,
                                            format='DD/MM/YYYY', key=f'stok8_date_picker_{selected_idx}_{selected_existing}')
                if st.button('📅 Seçilen miadı kaydet', key=f'stok8_date_save_{selected_idx}'):
                    try:
                        iso = chosen_date.isoformat()
                        if iso in existing_dates and iso != selected_existing:
                            raise ValueError('Bu miat tarihi zaten kayıtlı.')
                        if selected_existing == 'Yeni miat ekle':
                            entries = copy.deepcopy(date_item.get('expiryEntries') or [])
                            if entries:
                                entries.append({'date': iso, 'qty': 0})
                            else:
                                entries = [{'date': iso, 'qty': int(_count(date_item))}]
                            date_item['expiryEntries'] = entries
                        else:
                            for entry in date_item.get('expiryEntries') or []:
                                if entry.get('date') == selected_existing:
                                    entry['date'] = iso
                        date_item['expiry'] = min(e.get('date') for e in date_item.get('expiryEntries') or [] if e.get('date'))
                        date_item['date'] = dt.date.today().isoformat()
                        st.success('Miat tarihi kaydedildi.')
                        st.rerun()
                    except (ValueError, TypeError) as exc:
                        st.error(str(exc))
            with st.expander('📅 Çoklu miat ve miat bazında kutu miktarlarını düzenle'):
                indices = [r['_idx'] for r in rows]
                idx = st.selectbox('Malzeme', indices, format_func=lambda i: data[i].get('name', ''), key='stok8_miat_item')
                item = data[idx]
                entries = item.get('expiryEntries') or []
                edf = pd.DataFrame([{'Miat (YYYY-AA-GG)': e.get('date') or '', 'Kutu': e.get('qty')} for e in entries], columns=['Miat (YYYY-AA-GG)', 'Kutu'])
                with st.form(f'stok8_miat_form_{idx}'):
                    detail = st.data_editor(edf, num_rows='dynamic', hide_index=True, use_container_width=True, key=f'stok8_miat_detail_{idx}')
                    detail_save = st.form_submit_button('Miat detayını kaydet')
                if detail_save:
                    try:
                        updated = []
                        for _, entry in detail.iterrows():
                            date = str(entry['Miat (YYYY-AA-GG)']).strip()
                            if not date or date.lower() == 'nan':
                                continue
                            dt.date.fromisoformat(date)
                            qty = entry['Kutu']
                            if pd.isna(qty) or str(qty).strip() == '':
                                if len(detail) > 1:
                                    raise ValueError('Birden fazla miat varsa her satırın kutu miktarını girin.')
                                qty = None
                            else:
                                qty = float(qty)
                                if qty < 0 or qty != int(qty):
                                    raise ValueError('Kutu miktarı negatif veya kesirli olamaz.')
                                qty = int(qty)
                            updated.append({'date': date, 'qty': qty})
                        if len({e['date'] for e in updated}) != len(updated):
                            raise ValueError('Aynı miat iki kez girilemez.')
                        item['expiryEntries'] = updated
                        item['expiry'] = min((e['date'] for e in updated), default='')
                        if any(e['qty'] is not None for e in updated):
                            item['boxes'] = int(_count(item))
                        item['date'] = dt.date.today().isoformat()
                        st.success('Miat detayları kaydedildi.')
                        st.rerun()
                    except (ValueError, TypeError) as exc:
                        st.error(f'Kaydedilemedi: {exc}')
    with tabs[2]:
        target = st.number_input('Önerilen sipariş için hedef stok süresi (ay)', min_value=1, max_value=36, value=3, step=1, key='stok8_target')
        st.caption('Hedef stok = aylık ortalama tüketim × seçilen ay. Mevcut stok düşülür, kalan ihtiyaç tam kutuya yukarı yuvarlanır.')
        orders = _order_rows(data, target)
        st.dataframe(pd.DataFrame(orders, columns=['Birim', 'Malzeme', 'Mevcut Stok (kutu)', 'Mevcut Stok (test)', 'Aylık Tüketim (test)', 'Hedef (ay)', 'Önerilen Sipariş (kutu)', 'Önerilen Sipariş (test)']), use_container_width=True, hide_index=True)
        st.caption(f'{len(orders)} malzeme için sipariş önerisi var. Hedef {target} ay olarak hesaplandı.')
    with tabs[3]:
        archives = payload.setdefault('archives', [])
        st.subheader('Ay sonu sayım arşivi')
        st.caption('Arşiv, mevcut stokların o aya ait değiştirilemez bir kopyasını saklar. Sonraki düzenlemeler geçmiş sayımları etkilemez.')
        col_year, col_month = st.columns(2)
        with col_year:
            year = st.selectbox('Arşiv yılı', range(dt.date.today().year - 5, dt.date.today().year + 3), index=5, key='stok8_archive_year')
        with col_month:
            month = st.selectbox('Arşiv ayı', range(1, 13), index=dt.date.today().month - 1, format_func=lambda m: f'{m:02d}', key='stok8_archive_month')
        period = f'{year}-{month:02d}'
        existing = any(a.get('period') == period for a in archives)
        if existing:
            st.warning(f'{period} dönemi zaten arşivlenmiş. Önceki kayıt korunur; üzerine yazılamaz.')
        if st.button('🗂️ Ayı Arşivle', disabled=existing, key='stok8_archive_now'):
            archives.append({'period': period, 'created': dt.datetime.now(dt.timezone.utc).isoformat(), 'data': copy.deepcopy(data)})
            st.success(f'{period} dönemi {len(data)} malzemeyle arşivlendi. Kalıcı yedek için JSON dosyasını indirin.')
            st.rerun()
        st.divider()
        st.write(f'**Kayıtlı dönem: {len(archives)}**')
        if archives:
            archive_options = sorted(range(len(archives)), key=lambda i: archives[i].get('period', ''), reverse=True)
            selected = st.selectbox('Geçmiş sayım seçin', archive_options, format_func=lambda i: f"{archives[i].get('period', 'Tarihsiz')} — {len(archives[i].get('data') or [])} malzeme", key='stok8_archive_select')
            record = archives[selected]
            archived_rows = _rows(record.get('data') or [])
            st.dataframe(pd.DataFrame(archived_rows), use_container_width=True, hide_index=True)
            archived_excel = _excel(record.get('data') or [], [], st.session_state.get('stok8_target', 3))
            st.download_button('📊 Seçilen ayın Excel sayımını indir', archived_excel, file_name=f"Stok_Sayimi_{record.get('period', 'arsiv')}.xlsx", mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='stok8_archive_excel')
        else:
            st.info('Henüz arşiv yok. Sayım tamamlandığında ayı seçip Ayı Arşivle butonuna basın.')
    with tabs[4]:
        st.warning('Önemli: Streamlit üzerindeki değişikliklerin ve yeni arşivlerin kalıcı olması için güncel JSON yedeğini indirip güvenli bir yerde saklayın. Aynı dosya Android uygulamasına geri yüklenebilir.')
        export = copy.deepcopy(payload)
        st.download_button('📥 Android uyumlu JSON yedeğini indir', json.dumps(export, ensure_ascii=False, indent=2).encode('utf-8'), file_name='laboratuvar-stok-yedek-guncel.json', mime='application/json', key='stok8_json_out')
        st.download_button('📊 Excel raporunu indir', _excel(data, payload.get('archives') or [], st.session_state.get('stok8_target', 3)), file_name='Laboratuvar_Stok_Raporu.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='stok8_xlsx_out')
