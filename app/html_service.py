from __future__ import annotations

from pathlib import Path

from app.models import QuoteDocument
from app.output_utils import build_unique_output_path, sanitize_filename
from app.quote_service import format_currency
from app.template_registry import get_template


def render_quote_html(document: QuoteDocument) -> str:
    template = get_template(document.template_name)
    company_logo = (
        f"<div class='logo-badge'>{document.company.logo_text}</div>" if document.company.logo_text else ""
    )
    customer_html = "".join(f"<div>{line}</div>" for line in document.customer)
    head_html = "".join(f"<div><strong>{field.label}:</strong> {field.value}</div>" for field in document.head)
    items_html = "".join(
        "<tr>"
        f"<td><div>{item.item_name}</div><small class='idesc'>{item.description}</small></td>"
        f"<td>{item.quantity.normalize()} {item.unit}</td>"
        f"<td>{format_currency(item.unit_price)}</td>"
        f"<td>{format_currency(item.amount)}</td>"
        "</tr>"
        for item in document.items
    )
    totals_html = "".join(
        f"<tr class='ttl'><td class='right' colspan='3'>{total.label}</td><td>{format_currency(total.amount)}</td></tr>"
        for total in document.totals
    )
    notes_html = "".join(f"<div>{note}</div>" for note in document.notes)
    accept_html = (
        "<div id='accept'>Customer Acceptance"
        "<table><tr><td>Signature</td><td>Name</td><td>Date</td></tr></table></div>"
        if document.accept
        else ""
    )

    return f"""<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8">
    <title>Quotation</title>
    <style>
      body {{ font-family: Arial, sans-serif; padding: 0; margin: 0; color: #1A1A1A; }}
      #quotation {{ padding: 18px; width: 860px; margin: 0 auto; }}
      #company, #quoinfo, #items {{ width: 100%; border-collapse: collapse; }}
      #company, #quoinfo {{ margin-bottom: 28px; }}
      #company td, #quoinfo td, #items td, #items th {{ padding: 14px; }}
      #bigi {{ font-size: 30px; font-weight: bold; color: {template.title_color}; margin-bottom: 16px; }}
      #quoinfo {{ background: {template.info_background}; color: {template.info_text}; }}
      #quoinfo td {{ width: 50%; vertical-align: top; }}
      #items th {{ text-align: left; border-top: 2px solid {template.border_color}; border-bottom: 2px solid {template.border_color}; }}
      #items td {{ border-bottom: 1px solid {template.border_color}; }}
      .idesc {{ display: block; color: {template.muted_text}; margin-top: 4px; }}
      .ttl {{ background: {template.totals_background}; font-weight: bold; }}
      .right {{ text-align: right; }}
      #notes, #accept {{ margin-top: 28px; }}
      #notes {{ background: {template.notes_background}; padding: 14px; }}
      #accept table {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
      #accept td {{ border: 1px solid {template.border_color}; padding: 10px 10px 50px 10px; color: #9A9A9A; }}
      .logo-badge {{
        width: 84px; height: 84px; border-radius: 16px; background: {template.title_color};
        color: white; display: flex; align-items: center; justify-content: center; font-size: 28px; font-weight: bold;
      }}
    </style>
  </head>
  <body>
    <div id="quotation">
      <table id="company">
        <tr>
          <td>{company_logo}</td>
          <td class="right">
            {"".join(f"<div>{line}</div>" for line in document.company.lines)}
          </td>
        </tr>
      </table>
      <div id="bigi">QUOTATION</div>
      <table id="quoinfo">
        <tr>
          <td><strong>CUSTOMER</strong><br>{customer_html}</td>
          <td>{head_html}</td>
        </tr>
      </table>
      <table id="items">
        <tr><th>Item</th><th>Quantity</th><th>Unit Price</th><th>Amount</th></tr>
        {items_html}
        {totals_html}
      </table>
      <div id="notes">{notes_html}</div>
      {accept_html}
    </div>
  </body>
</html>"""


def export_quote_to_html(document: QuoteDocument, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    filename = f"{sanitize_filename(document.customer_name)}_{document.template_name}_quotation.html"
    output_path = build_unique_output_path(output_dir, filename)
    output_path.write_text(render_quote_html(document), encoding="utf-8")
    return output_path
