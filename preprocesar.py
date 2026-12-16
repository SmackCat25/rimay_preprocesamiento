#!/usr/bin/env python3
"""Pipeline de corpus bilingüe: quechua Collao + español.

Un solo punto de entrada para:
  - inspeccionar WAV segmentados y transcripciones antes de escribir;
  - procesar audio, auditar correcciones y exportar el corpus;
  - reconstruir un corpus ya consolidado a partir de su manifiesto.

No transcribe, no traduce y no valida automáticamente la pronunciación.
No usa Internet. No borra ni sobrescribe archivos de origen.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import logging
import math
import re
import shutil
import sys
import tempfile
import tomllib
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

LOG = logging.getLogger("preprocesar")
ID_PATTERN = re.compile(r"^(?P<base>(?:CLI|GEN|DOC|VOC)-\d{4})(?P<lang>[eq])(?P<take>.*)$", re.I)
BASE_PATTERN = re.compile(r"^(?:CLI|GEN|DOC|VOC)-\d{4}$", re.I)
APOSTROPHES = str.maketrans({"’": "'", "‘": "'", "´": "'", "`": "'", "ʼ": "'", "ʻ": "'"})
WORD_RE = re.compile(r"[\wáéíóúñ']+", re.I | re.UNICODE)
DEFAULT_PARAMS = dict(sr=16000, highpass_hz=70, trim_top_db=35, trim_margin_s=.05,
                      pad_s=.15, target_dbfs=-23, peak_dbfs=-1,
                      min_s=.30, max_s=30, min_bytes=2000, reject_clipping=.01,
                      review_snr_db=15, outlier_z=3)
SPLITS = ("train", "validation", "test")
DICTIONARY_COLUMNS = ["id", "audio_orig_es", "audio_orig_quy", "audio_mod_es", "audio_mod_quy",
                      "texto_es", "texto_quy", "split", "bloque", "speaker", "revisar"]


def norm(value: Any) -> str:
    """Normalización puramente tipográfica; preserva contrastes del Collao."""
    if value is None: return ""
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str(value)).translate(APOSTROPHES)).strip()


def csv_read(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def csv_write(path: Path, rows: list[dict], columns: list[str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    columns = columns or list(dict.fromkeys(k for r in rows for k in r))
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, columns, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for data in iter(lambda: f.read(2**20), b""):
            h.update(data)
    return h.hexdigest()


def resolve(base: Path, value: str) -> Path:
    p = Path(value).expanduser()
    return p.resolve() if p.is_absolute() else (base / p).resolve()


def parse_audio_filename(path: Path):
    m = ID_PATTERN.fullmatch(path.stem)
    if not m or path.suffix.lower() != ".wav": return None
    return m["base"].upper(), m["lang"].lower(), m["take"].upper()


def load_word(path: Path) -> dict[str, dict]:
    from docx import Document
    result = {}
    for t in Document(path).tables:
        headers = None
        for row in t.rows:
            cells = [norm(c.text) for c in row.cells]
            low = [s.casefold() for s in cells]
            if "id" in low and any("español" in c for c in low) and any("quechua" in c for c in low):
                headers = (low.index("id"), next(i for i,c in enumerate(low) if "español" in c),
                           next(i for i,c in enumerate(low) if "quechua" in c),
                           next((i for i,c in enumerate(low) if "observaciones" in c), None))
                continue
            if headers is None: continue
            a,b,c,d = headers
            if max(a,b,c) >= len(cells): continue
            base = cells[a].upper()
            if not BASE_PATTERN.fullmatch(base): continue
            if base in result:
                raise ValueError(f"ID duplicado en {path.name}: {base}")
            result[base] = {"text_spa": cells[b], "text_quy": cells[c],
                            "observacion": cells[d] if d is not None and d < len(cells) else ""}
    if not result:
        raise ValueError(f"No se encontraron tablas ID/Español/Quechua en {path}")
    return result


def load_excel(path: Path) -> dict[str, dict]:
    import pandas as pd
    result = {}
    for sheet, df in pd.read_excel(path, sheet_name=None, dtype=str).items():
        columns = list(df.columns)
        low = [str(c).strip().casefold() for c in columns]
        find = lambda key: next((i for i,c in enumerate(low) if key in c), None)
        ai,bi,ci,di = find("id"),find("español"),find("quechua"),find("observaciones")
        if None in (ai,bi,ci):
            raise ValueError(f"Hoja {sheet!r} sin columnas ID, Español y Quechua: {path}")
        for values in df.fillna("").itertuples(index=False, name=None):
            base = norm(values[ai]).upper()
            if not BASE_PATTERN.fullmatch(base): continue
            if base in result:
                raise ValueError(f"ID repetido en Excel {path.name}: {base} (hoja {sheet})")
            result[base] = {"text_spa": norm(values[bi]), "text_quy": norm(values[ci]),
                            "observacion": norm(values[di]) if di is not None else "", "hoja":sheet}
    return result


def load_transcript(path: Path) -> dict[str, dict]:
    if path.suffix.lower() == ".docx": return load_word(path)
    if path.suffix.lower() == ".xlsx": return load_excel(path)
    if path.suffix.lower() == ".csv":
        result = {}
        for row in csv_read(path):
            base = norm(row.get("id_base") or row.get("id") or "").upper()
            if not BASE_PATTERN.fullmatch(base): continue
            if base in result: raise ValueError(f"ID repetido en {path}: {base}")
            result[base] = {"text_spa": norm(row.get("text_spa") or row.get("Español")),
                            "text_quy": norm(row.get("text_quy") or row.get("Quechua")),
                            "observacion":norm(row.get("observacion") or "")}
        return result
    raise ValueError(f"Formato de transcripción no admitido: {path}")


@dataclass
class InputPair:
    source: str
    base: str
    take: str
    es: Path
    quy: Path
    sha_es: str
    sha_quy: str
    text_es: str
    text_quy: str
    observation: str
    speaker: str
    hoja: str = ""
    def key(self) -> str:
        return f"{self.source}|{self.base}|{self.take}|{self.sha_es}|{self.sha_quy}"


@dataclass
class Inventory:
    pairs: list[InputPair] = field(default_factory=list)
    without_pair: list[dict] = field(default_factory=list)
    without_text: list[dict] = field(default_factory=list)
    duplicates: list[dict] = field(default_factory=list)
    warnings: list[dict] = field(default_factory=list)
    totals: list[dict] = field(default_factory=list)


def scan_source(source: dict, base: Path, inventory: Inventory,
                seen_hashes: dict[tuple[str,str], InputPair]) -> None:
    name = str(source["name"]).strip()
    if not name: raise ValueError("source.name no puede estar vacío")
    doc = resolve(base, source["transcript"])
    if not doc.is_file(): raise FileNotFoundError(f"Transcripción: {doc}")
    text = load_transcript(doc)
    dirs = {}
    if source.get("mixed_dir"):
        dirs = {"e":resolve(base,source["mixed_dir"]), "q":resolve(base,source["mixed_dir"])}
    else:
        dirs = {"e":resolve(base,source["es_dir"]), "q":resolve(base,source["quy_dir"])}
    if any(not d.is_dir() for d in dirs.values()):
        raise FileNotFoundError(f"Carpetas de audio no encontradas para {name}: {dirs}")
    seen_dirs = {}
    for lang, directory in dirs.items():
        seen_dirs.setdefault(directory, set()).add(lang)
    sides: dict[tuple[str,str],dict[str,Path]] = defaultdict(dict)
    found = Counter()
    for directory, languages in seen_dirs.items():
        for p in sorted(directory.rglob("*")):
            if not p.is_file() or p.suffix.lower() != ".wav": continue
            parsed = parse_audio_filename(p)
            if not parsed:
                inventory.warnings.append(dict(source=name, file=str(p), motivo="nombre_no_reconocido"))
                continue
            ident, lang, take = parsed
            if lang not in languages: continue
            key = (ident,take)
            if lang in sides[key]:
                inventory.warnings.append(dict(source=name, file=str(p),
                                               motivo=f"colision_nombre_toma_con_{sides[key][lang]}"))
                # No elegir arbitrariamente una de dos rutas iguales con contenido desconocido.
                sides[key][lang] = None
            elif lang not in sides[key]:
                sides[key][lang] = p
            found[lang] += 1
    created = 0
    for (ident,take), pair in sorted(sides.items()):
        if set(pair) != {"e","q"} or any(v is None for v in pair.values()):
            inventory.without_pair.append(dict(source=name,id_base=ident,toma=take,
                                               wav_es=str(pair.get("e") or ""),
                                               wav_quy=str(pair.get("q") or ""),motivo="pareja_incompleta_o_colision"))
            continue
        if ident not in text or not text[ident]["text_spa"] or not text[ident]["text_quy"]:
            inventory.without_text.append(dict(source=name,id_base=ident,toma=take,
                                               wav_es=str(pair["e"]),wav_quy=str(pair["q"]),
                                               motivo="sin_traduccion_completa"))
            continue
        obs = text[ident]["observacion"]
        if re.search(r"\b(?:no hay audio|sin audio|no se grab[oó])\b", obs, re.I):
            inventory.warnings.append(dict(source=name,file=ident,motivo="observacion_sin_audio"))
            continue
        hash_es,hash_quy = sha256(pair["e"]),sha256(pair["q"])
        key_hash = (hash_es,hash_quy)
        record = InputPair(name,ident,take,pair["e"],pair["q"],hash_es,hash_quy,
                           text[ident]["text_spa"],text[ident]["text_quy"],obs,
                           str(source.get("speaker") or "pendiente_verificar"),text[ident].get("hoja", ""))
        if key_hash in seen_hashes:
            prev=seen_hashes[key_hash]
            inventory.duplicates.append(dict(source=name,id_base=ident,toma=take,
                                             duplica=f"{prev.source}/{prev.base}{prev.take}",
                                             texto_distinto=record.text_quy!=prev.text_quy,
                                             motivo="sha256_igual_en_ambos_wav"))
            if record.text_quy != prev.text_quy:
                inventory.warnings.append(dict(source=name,file=f"{ident}{take}",
                                               motivo="transcripcion_distinta_para_audio_identico"))
            continue
        seen_hashes[key_hash] = record
        inventory.pairs.append(record)
        created+=1
    inventory.totals.append(dict(source=name, transcripciones=len(text),
                                 wav_es_encontrados=found["e"],wav_quy_encontrados=found["q"],
                                 parejas_con_texto=created))


def inventory_from_config(config: dict, base: Path) -> Inventory:
    sources = config.get("source", [])
    if not sources: raise ValueError("El TOML debe tener al menos una sección [[source]]")
    if len(set(x["name"] for x in sources)) != len(sources):
        raise ValueError("Los source.name deben ser únicos")
    inv = Inventory()
    seen_hashes = {}
    for source in sources:
        scan_source(source,base,inv,seen_hashes)
    return inv


def word_replace(text: str, original: str, new: str) -> str:
    """Solo palabra o secuencia completa, sin confundir k/kh/k'/q."""
    pattern = re.compile(r"(?<![\w'])" + re.escape(original) + r"(?![\w'])", flags=re.I)
    def apply(m):
        value = m.group(0)
        return new[0].upper() + new[1:] if value and value[0].isupper() and new else new
    return pattern.sub(apply,text)


@dataclass
class Corrections:
    sentences: dict[str,list[dict]]
    variants: dict[str,str]
    known: set[str]
    contextual: dict[tuple[str,str],list[dict]]


def load_corrections(config:dict, base:Path) -> Corrections:
    opts=config.get("corrections",{})
    sentences:dict[str,list[dict]]=defaultdict(list)
    variants:dict[str,str]={}
    known:set[str]=set()
    contextual:dict[tuple[str,str],list[dict]]=defaultdict(list)
    if opts.get("sentences"):
        for r in csv_read(resolve(base,opts["sentences"])):
            base_id=norm(r.get("id_base", "")).upper()
            if base_id:
                sentences[base_id].append(r)
    if opts.get("variants"):
        for r in csv_read(resolve(base,opts["variants"])):
            target=norm(r.get("forma", ""))
            if not target: continue
            known.add(target.casefold())
            for spelling in str(r.get("variantes") or "").split(" | "):
                spelling=norm(spelling)
                if not spelling: continue
                key=spelling.casefold()
                if key in variants and variants[key]!=target:
                    # Se rechaza la ambigüedad en lugar de adivinar.
                    raise ValueError(f"Variante ortográfica ambigua: {spelling}: {variants[key]} / {target}")
                variants[key]=target
    if opts.get("contextual"):
        for r in csv_read(resolve(base,opts["contextual"])):
            source,ident = norm(r.get("bloque","")),norm(r.get("id_base", "")).upper()
            contextual[(source,ident)].append(r)
    return Corrections(sentences,variants,known,contextual)


def clean_text(pair:InputPair, rules:Corrections, apply_rules:bool, accept_proposed:bool):
    raw=pair.text_quy
    text=raw
    changes=[]
    for r in rules.sentences.get(pair.base,[]):
        if norm(r.get("texto_quy_original")) == text:
            proposed=norm(r.get("texto_quy_corregido"))
            if proposed and proposed!=text:
                if apply_rules:
                    changes.append(dict(tipo="frase_validada",antes=text,despues=proposed,estado="APLICADO"))
                    text=proposed
                else:
                    changes.append(dict(tipo="frase_validada",antes=text,despues=proposed,estado="PROPUESTA"))
    if rules.variants:
        # Orden: frases multi-palabra primero, después palabras. Las reglas nunca se infieren por similitud.
        for var,target in sorted(rules.variants.items(), key=lambda z:(-len(z[0]),z[0])):
            new=word_replace(text,var,target)
            if new!=text:
                changes.append(dict(tipo="variante_explicita",antes=var,despues=target,
                                    estado="APLICADO" if apply_rules else "PROPUESTA"))
                if apply_rules: text=new
    for r in rules.contextual.get((pair.source,pair.base),[]):
        state=norm(r.get("estado", "")).upper()
        accepted=state in {"APROBADA","APROBADO","VALIDADA","VALIDADO"} or (accept_proposed and state=="PROPONER")
        if not accepted: continue
        before,after=norm(r.get("palabra_original")),norm(r.get("palabra_propuesta"))
        if before and after and word_replace(text,before,after)!=text:
            changes.append(dict(tipo="contextual",antes=before,despues=after,
                                estado="APLICADO" if apply_rules else "PROPUESTA"))
            if apply_rules: text=word_replace(text,before,after)
    unknown=sorted({w.casefold() for w in WORD_RE.findall(text) if w.casefold() not in rules.known
                    and w.casefold() not in rules.variants})
    return text,changes,unknown


def stable_split(base_id:str, seed:str, ratios:list[float]) -> str:
    h=int(hashlib.md5(f"{seed}|{base_id}".encode("utf-8")).hexdigest(),16)/(2**128)
    if h < ratios[0]: return "train"
    if h < ratios[0]+ratios[1]: return "validation"
    return "test"


def assign_ids(pairs:list[InputPair], prefix:str, start:int, previous:Path|None=None) -> list[str]:
    current={}
    if previous:
        for r in csv_read(previous):
            if r.get("clave_estable") and r.get("id"):
                if r["clave_estable"] in current and current[r["clave_estable"]]!=r["id"]:
                    raise ValueError("Mapa de IDs previo inconsistente")
                current[r["clave_estable"]]=r["id"]
    used=set(current.values())
    regex=re.compile(re.escape(prefix)+r"-(\d+)$")
    next_num=max([start-1]+[int(m.group(1)) for v in used if (m:=regex.fullmatch(v))]) + 1
    result=[]
    for pair in pairs:
        key=pair.key()
        if key in current:
            result.append(current[key]);continue
        while f"{prefix}-{next_num:05d}" in used:
            next_num+=1
        sid=f"{prefix}-{next_num:05d}";next_num+=1
        current[key]=sid;used.add(sid);result.append(sid)
    return result


def process_audio(src:Path, dst:Path, params:dict) -> dict:
    import numpy as np
    import librosa
    import soundfile as sf
    from scipy.signal import butter, sosfiltfilt
    values=dict(sr_original=None,dur_original_s=None,dur_s=None,saturacion=None,snr_db=None,error="")
    if src.stat().st_size < params["min_bytes"]:
        values["error"]="archivo_demasiado_pequeno";return values
    try:
        audio,sr=sf.read(src,dtype="float32",always_2d=True)
        if sr <= 0 or len(audio)==0 or not np.isfinite(audio).all():
            values["error"]="audio_invalido";return values
        y=audio.mean(axis=1)
        values["sr_original"]=int(sr)
        values["dur_original_s"]=len(y)/sr
        values["saturacion"]=float(np.mean(np.abs(y)>=.999))
        y=(y-y.mean()).astype(np.float32)
        target=int(params["sr"])
        if sr != target:
            y=librosa.resample(y,orig_sr=sr,target_sr=target,res_type="soxr_hq")
        sos=butter(4,params["highpass_hz"],btype="highpass",fs=target,output="sos")
        y=sosfiltfilt(sos,y).astype(np.float32)
        frame,hop=int(.025*target),int(.010*target)
        if len(y)<frame:
            values["error"]="demasiado_corto";return values
        e=20*np.log10(librosa.feature.rms(y=y,frame_length=frame,hop_length=hop,center=True)[0]+1e-10)
        noise=float(np.percentile(e,10))
        threshold=max(float(e.max())-params["trim_top_db"],noise+6)
        active=np.where(e>threshold)[0]
        if not len(active):
            values["error"]="sin_voz";return values
        margin=int(params["trim_margin_s"]*target)
        lo=max(0,int(active[0])*hop-margin)
        hi=min(len(y),int(active[-1])*hop+frame+margin)
        y=y[lo:hi]
        if not len(y):
            values["error"]="recorte_vacio";return values
        voice=e[e>threshold]
        values["snr_db"]=float(10*np.log10(np.mean(10**(voice/10)))-noise)
        e2=20*np.log10(librosa.feature.rms(y=y,frame_length=frame,hop_length=hop,center=True)[0]+1e-10)
        mask=np.repeat(e2>threshold,hop)[:len(y)]
        if len(mask)<len(y):
            mask=np.pad(mask,(0,len(y)-len(mask)))
        rms=float(np.sqrt(np.mean(y[mask]**2))) if mask.any() else float(np.sqrt(np.mean(y*y)))
        if rms>1e-6:
            y=y*(10**(params["target_dbfs"]/20)/rms)
        peak=float(np.max(np.abs(y)))
        limit=10**(params["peak_dbfs"]/20)
        if peak>limit: y=y*(limit/peak)
        pad=np.zeros(int(params["pad_s"]*target),dtype=np.float32)
        y=np.concatenate((pad,y,pad))
        values["dur_s"]=len(y)/target
        sf.write(dst,y,target,subtype="PCM_16")
    except Exception as ex:
        values["error"]="error_audio_"+type(ex).__name__
        LOG.warning("No se pudo procesar %s: %s",src,ex)
        dst.unlink(missing_ok=True)
    return values


def robust_z(items:list[float]) -> list[float]:
    import numpy as np
    vals=np.asarray(items,dtype=float)
    if not len(vals): return []
    med=float(np.nanmedian(vals));mad=float(np.nanmedian(np.abs(vals-med)))*1.4826
    return ((vals-med)/mad).tolist() if mad>0 and math.isfinite(mad) else [0.0]*len(items)


def write_excel(path:Path, rows:list[dict], cols:list[str]) -> None:
    """Excel opcional para usuarios Windows. Los CSV son la fuente auditable."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb=Workbook();ws=wb.active;ws.title="diccionario_audios"
    ws.append(cols)
    for row in rows:
        data=[]
        for key in cols:
            val=row.get(key,"")
            # CSV formula injection / Excel formula injection: guardar siempre texto literal.
            if isinstance(val,str) and val[:1] in ("=","+","-","@"):
                val="'"+val
            data.append(val)
        ws.append(data)
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="1D3557")
        cell.alignment=Alignment(wrap_text=True)
    ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
    for i,k in enumerate(cols,1):
        ws.column_dimensions[get_column_letter(i)].width=(39 if k.startswith("texto") else 24 if k in ("bloque","revisar") else 19)
    wb.save(path)


def dictionary_rows(rows:list[dict]) -> list[dict]:
    result=[]
    for r in rows:
        result.append(dict(id=r["id"],audio_orig_es=Path(str(r.get("audio_spa_origen", ""))).name,
                           audio_orig_quy=Path(str(r.get("audio_quy_origen", ""))).name,
                           audio_mod_es=r["id"]+".wav",audio_mod_quy=r["id"]+".wav",
                           texto_es=r.get("text_spa", ""),texto_quy=r.get("text_quy", ""),
                           split=r.get("split", ""),bloque=r.get("bloque", ""),
                           speaker=r.get("speaker", "pendiente_verificar"),revisar=r.get("revisar", "")))
    return result


def create_hf_dataset(rows:list[dict], audio_dir:Path, dest:Path, sample_rate:int=16000) -> None:
    from datasets import Audio,Dataset,Features,Value
    struct={"bytes":Value("binary"),"path":Value("string")}
    keys=["id","text_quy","audio_quy","text_spa","audio_spa","speaker_quy","speaker_spa","split"]
    features=Features({"id":Value("string"),"text_quy":Value("string"),"audio_quy":Audio(sampling_rate=sample_rate),
                       "text_spa":Value("string"),"audio_spa":Audio(sampling_rate=sample_rate),
                       "speaker_quy":Value("string"),"speaker_spa":Value("string"),"split":Value("string")})
    features=Features({k:features[k] for k in keys})
    def snd(r,lang):
        f=audio_dir/lang/(r["id"]+".wav")
        return {"bytes":f.read_bytes(),"path":f.name}
    data={"id":[r["id"] for r in rows],"text_quy":[r["text_quy"] for r in rows],
          "audio_quy":[snd(r,"quy") for r in rows],"text_spa":[r["text_spa"] for r in rows],
          "audio_spa":[snd(r,"spa") for r in rows],
          "speaker_quy":[r.get("speaker") or "pendiente_verificar" for r in rows],
          "speaker_spa":[r.get("speaker") or "pendiente_verificar" for r in rows],
          "split":[r.get("split") or "" for r in rows]}
    raw_features=Features({k:(struct if k.startswith("audio_") else Value("string")) for k in keys})
    ds=Dataset.from_dict(data,features=raw_features).cast(features)
    ds.save_to_disk(str(dest))


def make_stage(destination:Path)->Path:
    if destination.exists(): raise FileExistsError(f"Ya existe {destination}; no se sobrescribirá.")
    destination.parent.mkdir(parents=True,exist_ok=True)
    return Path(tempfile.mkdtemp(prefix=".preproc_temporal_",dir=destination.parent))


def write_reports(stage:Path, inv:Inventory) -> None:
    reports=stage/"reporte";reports.mkdir(exist_ok=True)
    csv_write(reports/"sin_pareja.csv",inv.without_pair,
              ["source","id_base","toma","wav_es","wav_quy","motivo"])
    csv_write(reports/"sin_texto.csv",inv.without_text,
              ["source","id_base","toma","wav_es","wav_quy","motivo"])
    csv_write(reports/"duplicados_exactos.csv",inv.duplicates,
              ["source","id_base","toma","duplica","texto_distinto","motivo"])
    csv_write(reports/"advertencias.csv",inv.warnings,["source","file","motivo"])
    csv_write(reports/"por_fuente.csv",inv.totals)


def build(config_path:Path, output:Path|None, inspect_only:bool, hf:bool, apply_rules:bool,
          accept_proposed:bool, id_map:Path|None) -> None:
    config_path=config_path.resolve()
    base=config_path.parent
    with config_path.open("rb") as f:cfg=tomllib.load(f)
    inv=inventory_from_config(cfg,base)
    print("\nFUENTES:")
    for r in inv.totals: print(" ",r)
    print(f"Parejas con transcripción: {len(inv.pairs)} | sin pareja: {len(inv.without_pair)} | "
          f"sin texto: {len(inv.without_text)} | duplicados SHA256: {len(inv.duplicates)} | alertas: {len(inv.warnings)}")
    if inspect_only:
        print("Solo inspección: no se escribió ninguna salida.")
        return
    if not inv.pairs: raise ValueError("No hay parejas válidas para procesar")
    settings=cfg.get("general",{})
    params=DEFAULT_PARAMS|cfg.get("audio",{})
    prefix=str(settings.get("id_prefix","ak"))
    seed=str(settings.get("split_seed","allin-kawsay-v1"))
    split_ratios=list(settings.get("split_ratios",[.8,.1,.1]))
    if len(split_ratios)!=3 or any(v<0 for v in split_ratios) or abs(sum(split_ratios)-1)>1e-6:
        raise ValueError("split_ratios deben ser tres proporciones que sumen 1")
    output=output.resolve() if output else resolve(base,settings.get("output","outputs/resultado"))
    rules=load_corrections(cfg,base)
    pairs=sorted(inv.pairs,key=lambda p:(p.source,p.base,p.take,p.sha_quy))
    prev=id_map.resolve() if id_map else (resolve(base,settings["previous_id_map"]) if settings.get("previous_id_map") else None)
    ids=assign_ids(pairs,prefix,int(settings.get("id_start",1)),prev)
    stage=make_stage(output)
    try:
        write_reports(stage,inv)
        (stage/"audio_16k"/"quy").mkdir(parents=True)
        (stage/"audio_16k"/"spa").mkdir(parents=True)
        changes=[];new_words=[]; rows=[]
        for count,(pair,sid) in enumerate(zip(pairs,ids),1):
            texto,corr,unknown=clean_text(pair,rules,apply_rules,accept_proposed)
            for c in corr:
                changes.append(dict(id=sid,source=pair.source,id_base=pair.base,**c))
            for word in unknown:
                new_words.append(dict(id=sid,source=pair.source,id_base=pair.base,palabra=word,frase=texto))
            metrics={}
            for lang,src in (("quy",pair.quy),("spa",pair.es)):
                dst=stage/"audio_16k"/lang/(sid+".wav")
                m=process_audio(src,dst,params)
                metrics.update({k+"_"+lang:v for k,v in m.items()})
            row=dict(id=sid,clave_estable=pair.key(),fuente=pair.source,bloque=pair.source,
                     speaker=pair.speaker,id_base=pair.base,toma=pair.take,hoja=pair.hoja,
                     text_spa=pair.text_es,text_quy_original=pair.text_quy,text_quy=texto,
                     observacion=pair.observation,audio_spa_origen=str(pair.es),audio_quy_origen=str(pair.quy),
                     sha256_spa=pair.sha_es,sha256_quy=pair.sha_quy,**metrics)
            rows.append(row)
            if count%100==0: LOG.info("Procesadas %s/%s parejas",count,len(pairs))
        # Quality filtering of both languages, not just quechua.
        excluded=[];review=[]
        for r in rows:
            reasons=[]
            for lang in ("quy","spa"):
                err=r["error_"+lang]
                if err: reasons.append(f"{lang}:{err}");continue
                dur=float(r["dur_s_"+lang])
                real=dur-2*params["pad_s"]
                if real<params["min_s"]: reasons.append(lang+":muy_corto")
                if dur>params["max_s"]: reasons.append(lang+":muy_largo")
                if float(r["saturacion_"+lang])>params["reject_clipping"]:
                    reasons.append(lang+":saturacion_grave")
            r["motivo_exclusion"]=";".join(reasons)
            r["incluido"]=not reasons
            r["spa_ok"]=not any(x.startswith("spa:") for x in reasons)
            r["split"]=stable_split(r["id_base"],seed,split_ratios) if r["incluido"] else ""
            r["wav_quy"]=f"{output.name}/audio_16k/quy/{r['id']}.wav" if r["incluido"] else ""
            r["wav_spa"]=f"{output.name}/audio_16k/spa/{r['id']}.wav" if r["incluido"] else ""
        for source in sorted({r["bloque"] for r in rows}):
            selected=[r for r in rows if r["bloque"]==source and r["incluido"]]
            z_vals={}
            for lang in ("quy","spa"):
                duration=[max(1e-5,float(r["dur_s_"+lang])-2*params["pad_s"]) for r in selected]
                speed=[len(r["text_quy" if lang=="quy" else "text_spa"])/d for r,d in zip(selected,duration)]
                z_vals[lang]=robust_z(speed)
            duration_ratios=[(float(r["dur_s_quy"])-2*params["pad_s"])/
                             max(1e-5,float(r["dur_s_spa"])-2*params["pad_s"]) for r in selected]
            z_ratio=robust_z(duration_ratios)
            for i,r in enumerate(selected):
                alerts=[]
                for lang in ("quy","spa"):
                    if float(r["snr_db_"+lang])<params["review_snr_db"]: alerts.append("ruido_"+lang)
                    if 0<float(r["saturacion_"+lang])<=params["reject_clipping"]:
                        alerts.append("saturacion_leve_"+lang)
                    if abs(z_vals[lang][i])>params["outlier_z"]:
                        alerts.append("velocidad_atipica_"+lang)
                if abs(z_ratio[i])>params["outlier_z"]:alerts.append("duracion_quy_spa_atipica")
                r["revisar"]=";".join(alerts)
                if alerts:review.append(r)
        for r in rows:
            r.setdefault("revisar", "")
            if not r["incluido"]:
                excluded.append(r)
                for lang in ("quy","spa"):
                    (stage/"audio_16k"/lang/(r["id"]+".wav")).unlink(missing_ok=True)
        included=[r for r in rows if r["incluido"]]
        reports=stage/"reporte"
        csv_write(reports/"texto_corregido.csv",changes,["id","source","id_base","tipo","antes","despues","estado"])
        csv_write(reports/"palabras_nuevas.csv",new_words,["id","source","id_base","palabra","frase"])
        csv_write(reports/"revisar.csv",review)
        csv_write(reports/"excluidos.csv",excluded)
        csv_write(stage/"manifiesto.csv",rows)
        csv_write(stage/"id_map.csv",[{"clave_estable":r["clave_estable"],"id":r["id"]} for r in rows])
        dic=dictionary_rows(included)
        csv_write(stage/"diccionario_audios.csv",dic,DICTIONARY_COLUMNS)
        write_excel(stage/"diccionario_audios.xlsx",dic,DICTIONARY_COLUMNS)
        summary=dict(archivos_con_pareja=len(pairs),incluidos=len(included),excluidos=len(excluded),
                     sin_texto=len(inv.without_text),sin_pareja=len(inv.without_pair),
                     duplicados=len(inv.duplicates),revisar=len(review),
                     split=dict(Counter(r["split"] for r in included)),
                     fuentes=inv.totals,correcciones_aplicadas=sum(c["estado"]=="APLICADO" for c in changes))
        (reports/"resumen.json").write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding="utf-8")
        if hf and included:
            LOG.info("Generando Hugging Face Dataset")
            create_hf_dataset(included,stage/"audio_16k",stage/"dataset_hf",int(params["sr"]))
        stage.rename(output)
        print(json.dumps(summary,ensure_ascii=False,indent=2))
        print("Salida:",output)
    except Exception:
        LOG.exception("Error. Se conserva salida parcial en %s para diagnóstico",stage)
        raise


def path_under(root:Path,value:str)->Path:
    p=Path(str(value).replace("\\","/"))
    if p.is_absolute() or ".." in p.parts:
        raise ValueError(f"Ruta no segura: {value}")
    candidate=(root/p).resolve()
    if not candidate.is_relative_to(root.resolve()):
        raise ValueError(f"La ruta sale de la carpeta raíz: {value}")
    return candidate


def consolidate(manifest_path:Path,root:Path,output:Path,verify:bool,hf:bool)->None:
    manifest_path=manifest_path.resolve();root=root.resolve();output=output.resolve()
    records=csv_read(manifest_path)
    if not records:raise ValueError("El manifiesto está vacío")
    ids=[r.get("id", "") for r in records]
    if any(not x for x in ids) or len(set(ids))!=len(ids):
        raise ValueError("IDs vacíos o duplicados")
    sources=[];errors=[]
    for row in records:
        if not row.get("text_quy") or not row.get("text_spa"):
            errors.append(f"{row['id']}: falta texto de uno de los idiomas");continue
        try:
            a=path_under(root,row["wav_fuente_quy"])
            b=path_under(root,row["wav_fuente_spa"])
        except (KeyError,ValueError) as ex:
            errors.append(f"{row['id']}: {ex}");continue
        if not a.is_file() or not b.is_file() or not a.stat().st_size or not b.stat().st_size:
            errors.append(f"{row['id']}: falta WAV de origen ({a}, {b})")
        sources.append((row,a,b))
    if errors:
        raise ValueError("Falló la verificación:\n"+"\n".join(errors[:20])+
                         (f"\n... y {len(errors)-20} más" if len(errors)>20 else ""))
    print(f"Verificados: {len(sources)} pares y {len(sources)*2} WAV")
    if verify:
        print("Simulación: no se copió nada.");return
    stage=make_stage(output)
    try:
        (stage/"audio_16k"/"quy").mkdir(parents=True)
        (stage/"audio_16k"/"spa").mkdir(parents=True)
        final=[]
        for row,quy,spa in sources:
            sid=row["id"]
            shutil.copy2(quy,stage/"audio_16k"/"quy"/(sid+".wav"))
            shutil.copy2(spa,stage/"audio_16k"/"spa"/(sid+".wav"))
            r=row.copy();r["wav_quy"]=f"{output.name}/audio_16k/quy/{sid}.wav"
            r["wav_spa"]=f"{output.name}/audio_16k/spa/{sid}.wav"
            r.setdefault("bloque",r.get("conjunto_origen", ""))
            r.setdefault("speaker","pendiente_verificar")
            r.setdefault("revisar", "")
            r.setdefault("split", "")
            r.setdefault("audio_quy_origen", "");r.setdefault("audio_spa_origen", "")
            final.append(r)
        csv_write(stage/"manifiesto.csv",final)
        dic=dictionary_rows(final)
        csv_write(stage/"diccionario_audios.csv",dic,DICTIONARY_COLUMNS)
        write_excel(stage/"diccionario_audios.xlsx",dic,DICTIONARY_COLUMNS)
        (stage/"reporte").mkdir()
        # Si el manifiesto histórico vino con reportes de discrepancias,
        # conservarlos en el entregable sin interpretarlos como ya resueltos.
        for filename in ("diferencias_texto_23.csv", "coincidencias_62.csv", "excluidos_original_4.csv"):
            extra=manifest_path.parent/filename
            if extra.is_file():
                shutil.copy2(extra,stage/"reporte"/filename)
        (stage/"reporte"/"resumen.json").write_text(json.dumps({"incluidos":len(final),
                   "audios":2*len(final),"modo":"consolidar_desde_manifiesto"},indent=2),encoding="utf-8")
        if hf:create_hf_dataset(final,stage/"audio_16k",stage/"dataset_hf")
        stage.rename(output)
        print("Corpus consolidado:",output,"registros:",len(final))
    except Exception:
        LOG.exception("Fallo. Archivos parciales en %s",stage)
        raise


def main(argv=None):
    ap=argparse.ArgumentParser(description="Quechua Collao: audios e/q, texto, QC, Excel y Hugging Face")
    ap.add_argument("--verbose",action="store_true")
    sub=ap.add_subparsers(dest="command",required=True)
    for cmd in ("inspeccionar","ejecutar"):
        p=sub.add_parser(cmd,help="Inspeccionar sin cambios" if cmd=="inspeccionar" else "Preprocesar todas las parejas")
        p.add_argument("--config",required=True,type=Path)
        if cmd=="ejecutar":
            p.add_argument("--salida",type=Path,help="Carpeta de salida NUEVA")
            p.add_argument("--hf",action="store_true",help="Exportar además dataset_hf")
            p.add_argument("--aplicar-correcciones",action="store_true",help="Aplicar reglas explícitas; deja auditoría")
            p.add_argument("--aceptar-propuestas",action="store_true",help="Aplicar también estado PROPONER (requiere revisión humana)")
            p.add_argument("--id-map",type=Path,help="Mapa de IDs anterior para conservar identificadores")
    p=sub.add_parser("consolidar",help="Copiar WAV procesados desde manifiesto_TOTAL, sin recodificarlos")
    p.add_argument("--manifiesto",required=True,type=Path)
    p.add_argument("--raiz",required=True,type=Path)
    p.add_argument("--salida",required=True,type=Path)
    p.add_argument("--verificar",action="store_true",help="Verificar sin escribir")
    p.add_argument("--hf",action="store_true",help="Exportar dataset Hugging Face")
    args=ap.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(levelname)s: %(message)s")
    if args.command in ("inspeccionar","ejecutar"):
        build(args.config,getattr(args,"salida",None),args.command=="inspeccionar",
              getattr(args,"hf",False),getattr(args,"aplicar_correcciones",False),
              getattr(args,"aceptar_propuestas",False),getattr(args,"id_map",None))
    else:
        consolidate(args.manifiesto,args.raiz,args.salida,args.verificar,args.hf)

if __name__=="__main__":
    try:
        main()
    except (OSError,KeyError,ValueError,RuntimeError,ImportError) as ex:
        print(f"ERROR: {ex}",file=sys.stderr)
        raise SystemExit(2) from ex
