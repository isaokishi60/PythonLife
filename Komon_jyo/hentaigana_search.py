from pathlib import Path
import zipfile
import posixpath
import xml.etree.ElementTree as ET

FILE = (
    Path.home()
    / "OneDrive"
    / "ドキュメント"
    / "PythonWork"
    / "Komon_jyo"
    / "変体仮名マスター完成.xlsx"
)

SHEET = '変体仮名マスター'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def load_data(path):
    with zipfile.ZipFile(path) as z:
        def xml(name):
            return ET.fromstring(z.read(name))
        def rels(name):
            return {e.get('Id'): e.get('Target') for e in xml(name)}
        def resolve(base, target):
            return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(base, target))
        strings = [''.join(t.text or '' for t in e.findall('.//{*}t')) for e in xml('xl/sharedStrings.xml')] if 'xl/sharedStrings.xml' in z.namelist() else []
        def value(c):
            v = c.find('{*}v')
            if c.get('t') == 'inlineStr':
                return ''.join(t.text or '' for t in c.findall('.//{*}t'))
            if v is None: return ''
            return strings[int(v.text)] if c.get('t') == 's' else (v.text or '')
        sheet = next(e for e in xml('xl/workbook.xml').findall('.//{*}sheet') if e.get('name') == SHEET)
        target = resolve('xl', rels('xl/_rels/workbook.xml.rels')[sheet.get(R+'id')])
        meta = xml('xl/metadata.xml')
        future = next(e for e in meta.findall('{*}futureMetadata') if e.get('name') == 'XLRICHVALUE')
        vm = meta.find('{*}valueMetadata')
        rich = xml('xl/richData/rdrichvalue.xml')
        links = xml('xl/richData/richValueRel.xml')
        targets = rels('xl/richData/_rels/richValueRel.xml.rels')
        structures = xml('xl/richData/rdrichvaluestructure.xml')
        def picture(c):
            if c is None or not c.get('vm'): return None
            idx = int(c.get('vm')) - 1
            f = int(vm[idx].find('{*}rc').get('v'))
            rv = rich[int(future[f].find('.//{*}rvb').get('i'))]
            keys = list(structures[int(rv.get('s'))])
            k = next(i for i,e in enumerate(keys) if e.get('n') == '_rvRel:LocalImageIdentifier')
            link = links[int(rv[k].text)].get(R+'id')
            return z.read(resolve('xl/richData', targets[link]))
        result = []
        for row in xml(target).findall('.//{*}sheetData/{*}row'):
            if row.get('r') == '1': continue
            cells = {c.get('r').rstrip('0123456789'):c for c in row}
            d = {k:value(c) for k,c in cells.items() if k != 'D'}
            if not d.get('B'): continue
            d['image'] = picture(cells.get('D'))
            result.append(d)
        return result

def main():
    import streamlit as st
    st.set_page_config(page_title='変体仮名検索', layout='wide')
    st.title('変体仮名検索')
    @st.cache_data
    def cached(path, stamp):
        return load_data(path)
    try:
        rows = cached(str(FILE), FILE.stat().st_mtime_ns)
    except Exception as e:
        st.error(f'Excelを読み込めません：{e}')
        st.stop()
    a,b,c = st.columns(3)
    reading = a.selectbox('読み', ['すべて'] + list(dict.fromkeys(r['B'] for r in rows)))
    mother = b.text_input('字母（漢字）')
    source = c.selectbox('出典', ['すべて'] + list(dict.fromkeys(r.get('E','') for r in rows)))
    size = st.slider('画像の幅', 60, 220, 120, 20)
    found = [r for r in rows if (reading=='すべて' or r['B']==reading) and (not mother.strip() or mother.strip() in r.get('C','')) and (source=='すべて' or r.get('E','')==source)]
    st.write(f'検索結果：{len(found)}件（全{len(rows)}件）')
    for start in range(0,len(found),5):
        for col,r in zip(st.columns(5),found[start:start+5]):
            with col:
                st.subheader(f"{r['B']} ／ {r.get('C','')}")
                if r['image']: st.image(r['image'],width=size)
                else: st.caption('画像なし')
                st.caption(r.get('E',''))
                if r.get('F'): st.write(r['F'])
                st.caption(f"ID: {r.get('A','')}")

if __name__ == '__main__':
    main()
