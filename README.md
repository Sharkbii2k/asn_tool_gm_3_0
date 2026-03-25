# ASN Tool GM 3.0

Build mới từ đầu.

- Packing đơn: Item | Rev | Qty
- Packing đôi: Item A | Rev A | Item B | Rev B | Qty
- Tính single theo Item
- Tính pair theo Item A + Item B
- Rev giữ lại để hiển thị
- Result tách theo Rev
- Thiếu 1 bên pair thì bỏ qua
- Excel clean với Total Cartons ở góc phải

## Run
pip install -r requirements.txt
uvicorn main:app --reload
