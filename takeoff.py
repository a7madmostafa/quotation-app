import io
from collections import Counter
from ezdxf import recover
from ezdxf.dynblkhelper import get_dynamic_block_definition

UNITS = {4: 0.001, 5: 0.01, 6: 1.0}  # DXF $INSUNITS -> metres

def read_dxf(data):
    doc, _ = recover.read(io.BytesIO(data))
    counts, lengths = Counter(), Counter()
    def walk(entities, times=1, depth=0):
        for e in entities:
            t = e.dxftype()
            if t == "INSERT":
                real = get_dynamic_block_definition(e)
                name = real.name if real else e.dxf.name
                n = times * e.mcount
                if not name.startswith("*"): counts[(name, e.dxf.layer)] += n
                block = e.block()
                if block is not None and depth < 5: walk(block, n, depth + 1)
            elif depth == 0 and t == "LINE":
                lengths[e.dxf.layer] += (e.dxf.end - e.dxf.start).magnitude
            elif depth == 0 and t == "LWPOLYLINE":
                for part in e.virtual_entities():  # straight segments and arcs
                    if part.dxftype() == "LINE":
                        lengths[e.dxf.layer] += (part.dxf.end - part.dxf.start).magnitude
                    else:
                        sweep = (part.dxf.end_angle - part.dxf.start_angle) % 360
                        lengths[e.dxf.layer] += part.dxf.radius * sweep * 3.141592653589793 / 180
    walk(doc.modelspace())
    return counts, lengths, doc.header.get("$INSUNITS", 0)
