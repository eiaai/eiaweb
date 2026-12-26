from pathlib import Path
import sys
base=Path(__file__).resolve().parent
parts=sorted(base.glob('EIA_XML_Sync_Stable_V1_完整便携包.zip.part*'))
if len(parts)!=6:
    raise SystemExit(f'需要同一目录下6个part文件，当前找到{len(parts)}个')
out=base/'EIA_XML_Sync_Stable_V1_完整便携包.zip'
with out.open('wb') as w:
    for p in parts:
        with p.open('rb') as r:
            while chunk:=r.read(1024*1024): w.write(chunk)
print(out)
