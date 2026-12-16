"""Pruebas con señales sintéticas: no contienen voz ni datos personales."""
from pathlib import Path
import csv
import json
import math
import sys

import numpy as np
import pytest
import soundfile as sf
from docx import Document
from openpyxl import Workbook

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import preprocesar as p


def tone(path:Path, hz:int=180, sr:int=16000):
    path.parent.mkdir(parents=True,exist_ok=True)
    t=np.arange(int(.85*sr))/sr
    y=np.zeros(len(t),dtype=np.float32)
    start=int(.15*sr);end=int(.72*sr)
    wave=.22*np.sin(2*math.pi*hz*t[start:end])
    wave*=np.sin(np.linspace(.02,math.pi-.02,end-start))**.4
    y[start:end]=wave
    sf.write(path,y,sr,subtype="PCM_16")


def make_docs(tmp:Path):
    xlsx=tmp/"holguer.xlsx"
    wb=Workbook();ws=wb.active;ws.title="13_12"
    ws.append(["N°","ID","Quién habla","Español","Quechua (corrija o escriba aquí)","Observaciones"])
    ws.append([1,"DOC-0001","Paciente","Buenos días.","Imaynalla kashanki",""])
    ws.append([2,"DOC-0002","Paciente","Hola.","Allin p'unchaw",""])
    wb.save(xlsx)
    doc=Document();table=doc.add_table(rows=1,cols=3)
    for c,v in zip(table.rows[0].cells,["ID","Español","Quechua"]):c.text=v
    for values in [["GEN-0001","Hola, doctor.","Allinllachu"],
                   ["GEN-0002","Sin traducción.",""]]:
        cells=table.add_row().cells
        for cell,val in zip(cells,values):cell.text=val
    doc.save(tmp/"bloque.docx")


def config(tmp:Path):
    (tmp/"config.toml").write_text('''
[general]
output="resultado"
id_prefix="ak"
[audio]
min_bytes=200
min_s=0.2
[[source]]
name="holguer"
mixed_dir="audios_holguer"
transcript="holguer.xlsx"
[[source]]
name="20261213"
mixed_dir="audios_13"
transcript="bloque.docx"
''',encoding="utf-8")
    return tmp/"config.toml"


def test_names_and_transcripts(tmp_path):
    make_docs(tmp_path)
    assert len(p.load_transcript(tmp_path/"holguer.xlsx"))==2
    assert len(p.load_transcript(tmp_path/"bloque.docx"))==2
    assert p.parse_audio_filename(Path("CLI-0001q (2).wav"))==("CLI-0001","q"," (2)")
    assert p.parse_audio_filename(Path("VOC-0222ev2.wav"))==("VOC-0222","e","V2")
    assert p.parse_audio_filename(Path("DOC-0001.wav")) is None
    assert p.norm("k’anchay") == "k'anchay"
    assert p.word_replace("q'ala khala","khala","kala")=="q'ala kala"


def test_inspect_and_build(tmp_path):
    make_docs(tmp_path)
    cfg=config(tmp_path)
    for ident,sources in (("DOC-0001",[""," (1)"]),("DOC-0002",[""])):
        for take in sources:
            for lang in "eq":
                tone(tmp_path/"audios_holguer"/(ident+lang+take+".wav"), (205 if ident=="DOC-0001" else 255) + (25 if take else 0) + (120 if lang=="e" else 0))
    for ident in ("GEN-0001","GEN-0002"):
        for lang in "eq":
            tone(tmp_path/"audios_13"/(ident+lang+".wav"), (590 if ident=="GEN-0001" else 630) + (125 if lang=="e" else 0))
    # Si el nombre del audios se duplica con otro texto, se observa por SHA256 sin perder origen.
    p.build(cfg,None,True,False,False,False,None)
    p.build(cfg,None,False,False,False,False,None)
    out=tmp_path/"resultado"
    rows=p.csv_read(out/"manifiesto.csv")
    assert len(rows)==4
    assert all(r["incluido"]=="True" for r in rows)
    assert len(list((out/"audio_16k"/"quy").glob("*.wav")))==4
    assert len(list((out/"audio_16k"/"spa").glob("*.wav")))==4
    assert len(p.csv_read(out/"diccionario_audios.csv"))==4
    assert len(p.csv_read(out/"reporte"/"sin_texto.csv"))==1
    assert len(p.csv_read(out/"id_map.csv"))==4
    with pytest.raises(FileExistsError):p.build(cfg,None,False,False,False,False,None)


def test_consolidate_dynamic_not_hardcoded(tmp_path):
    src=tmp_path/"hist"
    tone(src/"quy"/"original.wav",190)
    tone(src/"spa"/"original.wav",300)
    rows=[]
    for i in range(1,4):
        rows.append(dict(id=f"ak-{i:05d}",text_quy="Rimaykullayki",text_spa="Buenos días",
                         wav_fuente_quy="hist/quy/original.wav",wav_fuente_spa="hist/spa/original.wav",
                         bloque="B01",speaker="pendiente_verificar",split="train"))
    p.csv_write(tmp_path/"manifest.csv",rows)
    dest=tmp_path/"total"
    p.consolidate(tmp_path/"manifest.csv",tmp_path,dest,True,False)
    assert not dest.exists()
    p.consolidate(tmp_path/"manifest.csv",tmp_path,dest,False,False)
    assert len(list((dest/"audio_16k"/"quy").glob("*.wav")))==3
    assert len(p.csv_read(dest/"diccionario_audios.csv"))==3
    with pytest.raises(FileExistsError):p.consolidate(tmp_path/"manifest.csv",tmp_path,dest,False,False)
