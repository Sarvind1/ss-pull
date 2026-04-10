from pull_ss import main as fetch_netsuite_df
import pandas as pd
import xlwings as xw
from datetime import datetime, timezone

COLUMN_MAPPING_YW1 = {
    "CUSTCOL_RG_PO_BATCH_ID.name": "Batch Id",
    "tranid": "Document Number",
    "custcol_rg_trxln_asin": "ASIN",
    "item_text": "Item",
    "memomain": "IC PO",
    "item.custitem_ic_sku": "IC SKU",
    "custbody_rg_procurement_manger_text": "SM",
    "custbody_rg_supplier_manager_text": "CM",
    "csegrs_associated_b_text": "Associated Brands",
    "item.displayname": "Description",
    "item.custitem_ic_chinese_description": "Chinese Description",
    "item.custitem_rg_material_composition": "Material Composition",
    "vendor.entityid": "ID",
    "vendor.altname": "Name",
    "vendor.custentity_ic_cn_ven_name": "IC CN Vendor Name",
    "fxamount": "Amount",
    "quantity": "Quantity",
    "currency_text": "Currency",
    "item.custitemrg_pal_eanupc_palletbarcode": "PAL | Pallet EAN/UPC BARCODE",
    "item.upccode": "UPC Code",
    "custbody_rg_market_place_text": "Market Place",
    "item.custitem_rg_itemfield_hscode": "HS Code (EU)",
    "item.custitem_rg_itemfield_hscodeuk": "HS Code (UK)",
    "item.custitem_rg_itemfield_hscodeus": "HS Code (US)",
    "item.custitem_rg_itemfield_hscodeca": "HS Code | CA",
    "item.custitem_rg_item_hscodeussection301": "HS Code | US Section 301",
    "vendor.custentity_ic_tax_compliance_ven_text": "IC Tax Compliance",
    "CUSTCOL_RG_PO_BATCH_ID.custrecord_po_batch_inbship_no_text": "INBSHIP",
    "custbody_ic_tax_compliace_po_text": "PO IC Tax Compliance"
}

COLUMN_MAPPING_SM_CM = {
    "entityid": "id",
    "altname": "name",
    "email": "email",
    "altemail": "alt. email",
    "custentity_rg_sup_manager_text": "cm",
    "custentity_rg_cat_man_email": "cm email",
    "custentity_rg_procurement_mang_text": "sm"
}

def write_df_to_excel(df, excel_path):
    wb = xw.Book(excel_path)
    sheet = wb.sheets[0]

    last_row = sheet.range("A" + str(sheet.cells.last_cell.row)).end("up").row
    clear_range = f"A2:AC{last_row}"
    sheet.range(clear_range).value = None

    values = df.astype(str).values.tolist()
    sheet.range("A2").value = values

    wb.save()
    wb.close()
    print(f"DataFrame written to {excel_path}")


def transform(df: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    df = df.rename(columns={old: new for old, new in mapping.items() if old in df.columns})
    df = df[[col for col in mapping.values() if col in df.columns]]
    return df

def run(search_id: str, search_type: str):
    if search_id=="115452":
        df = fetch_netsuite_df(search_id, search_type)
        if df.empty:
            return df
        df = transform(df, COLUMN_MAPPING_YW1).copy()
        return df
    elif search_id=="115663":
        df = fetch_netsuite_df(search_id, search_type)
        if df.empty:
            return df
        df = transform(df, COLUMN_MAPPING_SM_CM).copy()
        if "sm" in df.columns:
            df["sm"] = df["sm"].fillna("").astype(str)

            df["sm email"] = (
                df["sm"]
                .str.strip()
                .str.lower()
                .str.split(" ", n=1, expand=True)
                .fillna("")                      # handle missing parts
                .agg(lambda x: ".".join(x), axis=1)
                + "@razor-group.com"
            )
        else:
            print("Column 'sm' not found in DF. Available columns:", df.columns)
            df["sm email"] = ""
        return df
    elif search_id=="115780":
        df = fetch_netsuite_df(search_id, search_type)
        return df
    else:
        print("Invalid Search ID")

if __name__ == "__main__":
    start_ts = datetime.now(timezone.utc)
    print(f"\nSTART TIME (UTC): {start_ts}\n")

    # final_df = run("115663", "vendor")
    # final_df.to_csv('Vendor_SM_CM_List.csv', index=False, encoding='utf-8')

    # final_df = run("115452", "transaction")
    # excel_path = r"C:\Users\SupplierCommunicatio\OneDrive - Razor HQ GmbH & Co. KG\Razor - Chetan_Locale\Shipping_Orders\YW1_Inbound_PL.xlsx"
    # write_df_to_excel(final_df, excel_path)

    final_df = run("115780", "customrecord_po_batch_details")
    final_df.to_csv('Batch_Line_OTIF.csv', index=False, encoding='utf-8')

    end_ts = datetime.now(timezone.utc)
    minutes_taken = round((end_ts - start_ts).total_seconds() / 60, 2)
    print(f"\nEND TIME (UTC): {end_ts}")
    print(f"TOTAL TIME TAKEN: {minutes_taken} minutes\n")

    print("Process completed.")