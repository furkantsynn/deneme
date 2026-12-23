import dataiku
from io import BytesIO

folder = dataiku.Folder("bilanco_sunum")

buffer = BytesIO()

prs.save(buffer)

buffer.seek(0)

with folder.get_writer("finansal_rapor.pptx") as writer:
    writer.write(buffer.getvalue())




from datetime import datetime

file_name = f"finansal_rapor_{datetime.now():%Y_%m}.pptx"

buffer = BytesIO()

prs.save(buffer)

buffer.seek(0)

with folder.get_writer(file_name) as writer:
    writer.write(buffer.getvalue())
