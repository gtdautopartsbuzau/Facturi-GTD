from flask import Flask, request, send_file, render_template_string
import pandas as pd

app = Flask(__name__)

HTML = """
<h2>Incarca fisier Excel</h2>
<form method=post enctype=multipart/form-data>
  <input type=file name=file>
  <input type=submit value=Proceseaza>
</form>
"""

@app.route('/', methods=['GET', 'POST'])
def upload_file():
    if request.method == 'POST':
        file = request.files['file']
        file.save("input.xlsx")

        df = pd.read_excel("input.xlsx").dropna(subset=['Cheie'])
        df['Cod Client'] = df['Cheie'].astype(str).str.extract(r'EPS(\\d+)', expand=False).astype(int)
        df['Valoare Factura'] = pd.to_numeric(df['Valoare Factura'], errors='coerce')
        df['Total Factura'] = (df['Valoare Factura'] * 1.05).round(2)

        df = df[['Nr. Factura','Data Factura','Valoare Factura','Cod Client','Total Factura']]
        df_tot = df.groupby('Cod Client', as_index=False)['Total Factura'].sum().sort_values('Cod Client')

        output = "output.xlsx"

        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df_tot.to_excel(writer, 'Total pe Clienti', index=False)

            wb = writer.book
            bold = wb.add_format({'bold': True})
            money = wb.add_format({'num_format': '#,##0.00'})
            bold_money = wb.add_format({'bold': True, 'num_format': '#,##0.00'})

            ws = writer.sheets['Total pe Clienti']
            ws.set_column('A:A', 12)
            ws.set_column('B:B', 16, money)

            for cod in sorted(df['Cod Client'].unique()):
                sub = df[df['Cod Client'] == cod].drop(columns=['Cod Client'])
                name = str(cod)[:31]
                sub.to_excel(writer, name, index=False)

                ws = writer.sheets[name]
                ws.set_column('A:A', 15)
                ws.set_column('B:B', 14)
                ws.set_column('C:C', 16, money)
                ws.set_column('D:D', 16, money)

                last = len(sub) + 1
                total = float(sub['Total Factura'].sum())
                ws.write(f"C{last+1}", "Total:", bold)
                ws.write_number(last, 3, total, bold_money)

        return send_file(output, as_attachment=True)

    return render_template_string(HTML)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
