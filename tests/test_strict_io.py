"""Синтетические интеграционные тесты; реальных ИО/ТБ нет."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from odf.opendocument import OpenDocumentSpreadsheet
from odf.table import Table, TableRow, TableCell, CoveredTableCell
from odf.text import P, Span
from openpyxl import Workbook

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import fill_signals_ods as z
from io_package import Hold, Package
from io_preflight import (BASE, MODID, NETID, CAB, CABN, RACK, RACKN, RACKPOS, SLOT, MOD, MODN,
                          NAME, TYPE, ALIAS, LUSON, LUSO, EXPORT, TEMPLATE, CHANNEL, KIND, LINK,
                          colname)

CABINET="TEST.УСО"
SCOLS=list(MODID)+( [LUSON,LUSO,EXPORT,TEMPLATE,CHANNEL,KIND,LINK,"%XT%","%ID%","%caption%"])
NCOLS=list(NETID)+[LUSON,LUSO,EXPORT,TEMPLATE,CHANNEL,KIND,LINK,"%numCI%","%diagNet%","%cell%","%XT%","%caption%"]
MCOLS=list(MODID)+[LUSON,LUSO,TEMPLATE,"%daigModN%",NAME]
RCOLS=list(BASE)+[LUSON,LUSO,TEMPLATE,"%rackCaption%"]
CCOLS=[CABN,CAB,LUSON,LUSO,TEMPLATE]
PT={"%usoN%":"1","%uso%":CABINET,"%rackPos%":"1","%rackN%":"1","%rack%":"A1",
    LUSON:"$Шкафы.$A$5",LUSO:"$Шкафы.$B$5"}


def rr(name,a,r,b,e):
    return f"$'{name}'.${colname(a)}${r}:${colname(b)}${e}"


def cell(value="", formula=None, repeated=1, covered=False, nested=False):
    if covered:return CoveredTableCell(numbercolumnsrepeated=repeated)
    c=TableCell(valuetype="string")
    if formula:c.setAttribute("formula",formula)
    if repeated!=1:c.setAttribute("numbercolumnsrepeated",repeated)
    if value:
        if nested:
            p=P();p.addElement(Span(text=value));c.addElement(p)
        else:c.addElement(P(text=str(value)))
    return c


def put(t,values,repeat=1):
    r=TableRow(numberrowsrepeated=repeat)
    for v in values:
        r.addElement(v if hasattr(v,"qname") else cell(v))
    t.addElement(r)


def table(doc,name,cols):
    t=Table(name=name);doc.spreadsheet.addElement(t)
    put(t,[""]);put(t,[""]);put(t,cols)
    return t


def lined(cols,d,tail=()):
    return [d.get(m,"") if not (m==NAME and isinstance(d.get(m),tuple)) else d[m][0 if i==cols.index(NAME) else 1]
            for i,m in enumerate(cols)]+list(tail)


def make_fixture(path, *, mutation=None, shifted=0, sparse=False):
    d=OpenDocumentSpreadsheet()
    sigcols=[""]*shifted+SCOLS
    netcols=[""]*shifted+NCOLS
    stcols=[""]+SCOLS
    ntcols=[""]+NCOLS
    # Для смещённого целевого листа копирование по геометрии остаётся согласованным.
    sservice=rr("Сигналы-шэ",1,5,len(stcols),6)
    s_di=rr("Сигналы-шэ",1,7,len(stcols),9)
    s_rs=rr("Сигналы-шэ",1,10,len(stcols),11)
    nservice=rr("Сети-шэ",1,5,len(ntcols),6)
    n_rs=rr("Сети-шэ",1,7,len(ntcols),9)
    rtemplate=rr("Корзины-шэ",1,5,len(RCOLS)+1,6)
    mtemplate=rr("Модули-шэ",1,5,len(MCOLS)+1,7)
    exps=rr("Сигналы-шэ",1,20,2,20)
    expn=rr("Сети-шэ",1,20,2,20)
    reqref=rr("Сети-шэ",1,21,2,21)
    # Родительские листы.
    t=table(d,"Шкафы",CCOLS);put(t,[""])
    put(t,lined(CCOLS,PT|{TEMPLATE:rtemplate}))
    t=table(d,"Корзины",RCOLS);put(t,[""])
    put(t,lined(RCOLS,PT|{TEMPLATE:mtemplate,"%rackCaption%":"SYNTH-RACK"}))
    t=table(d,"Модули",MCOLS);put(t,lined(MCOLS,{TEMPLATE:sservice}))
    m1=PT|{SLOT:"1",MOD:"A1.1",MODN:"1",NAME:"SYNTH-DI",TYPE:"DI",ALIAS:"001","%daigModN%":"1",TEMPLATE:s_di}
    m2=PT|{SLOT:"2",MOD:"A1.2",MODN:"2",NAME:"SYNTH-RS",TYPE:"RS",ALIAS:"002","%daigModN%":"2",TEMPLATE:s_rs}
    if mutation=="model":m1=m1|{NAME:("SYNTH-DI","OTHER")}
    put(t,lined(MCOLS,m1));put(t,lined(MCOLS,m2))
    # Справочник корзин вне выбранной области шаблона.
    rtcols=[""]+RCOLS
    t=table(d,"Корзины-шэ",rtcols)
    put(t,[""]*len(rtcols)+["Корзина","Шаблон"])
    put(t,[rtemplate])
    put(t,lined(rtcols,{RACK:"A1",RACKPOS:"1"},["SYNTH-RACK",mtemplate]))
    # Справочник модулей вне шаблона с теми же маркерами.
    mtcols=[""]+MCOLS
    t=table(d,"Модули-шэ",mtcols)
    put(t,[""]*len(mtcols)+["Модуль","Тип","Шаблон генерации"])
    put(t,[mtemplate]);put(t,lined(mtcols,{SLOT:"1",MOD:"%rack%.1"}))
    put(t,lined(mtcols,{SLOT:"2",MOD:"%rack%.2"},["SYNTH-DI","DI",s_di]))
    put(t,[""]*len(mtcols)+["SYNTH-RS","RS",s_rs])
    # Шаблон сигналов: физические позиции, разреженный список DI 1/3 и RS-контейнер.
    t=table(d,"Сигналы-шэ",stcols);put(t,[""])
    put(t,[sservice]);put(t,lined(stcols,{TEMPLATE:nservice,EXPORT:exps}))
    put(t,[s_di])
    fields={m:m for m in MODID+(LUSON,LUSO)}
    put(t,lined(stcols,fields|{CHANNEL:"1",KIND:"idDI",LINK:cell("D%alias%+1",formula="of:=UNKNOWN()") if mutation=="template_formula" else "D%alias%+1",EXPORT:exps}))
    put(t,lined(stcols,{CHANNEL:cell("3",nested=True),KIND:"idDI",LINK:"D%alias%+3",EXPORT:exps}))
    put(t,[s_rs]);put(t,lined(stcols,fields|{TEMPLATE:n_rs,EXPORT:exps}))
    put(t,[""],repeat=8);put(t,["EXPORT"])
    # Сети: формулы счётчиков соответствуют штатному проверяемому профилю.
    t=table(d,"Сети-шэ",ntcols);put(t,[""])
    put(t,[nservice]);put(t,lined(ntcols,{TEMPLATE:reqref,EXPORT:expn}))
    put(t,[n_rs])
    numcol=colname(ntcols.index("%numCI%")+1)
    diagcol=colname(ntcols.index("%diagNet%")+1)
    nfields={m:m for m in NETID+(LUSON,LUSO)}
    fci=f"of:=IF(ISNUMBER(OFFSET([.{numcol}8];-1;0)+1) ; OFFSET([.{numcol}8];-1;0) +1 ; 1)"
    fd=f"of:=IF(ISNUMBER(OFFSET([.{diagcol}8];-1;0)+0) ; OFFSET([.{diagcol}8];-1;0)+1 ; 10)"
    put(t,lined(ntcols,nfields|{CHANNEL:"1",KIND:"idDiagNet",LINK:"N%alias%+1",EXPORT:expn,
        TEMPLATE:reqref,"%numCI%":cell("1",formula=fci),"%diagNet%":cell("1",formula=fd)}))
    put(t,lined(ntcols,{CHANNEL:"3",KIND:"idDiagNet",LINK:"N%alias%+3",EXPORT:expn,TEMPLATE:reqref,
        LUSON:LUSON,LUSO:LUSO,"%diagNet%":cell("2",formula=f"of:=[.{diagcol}8]+1")}))
    put(t,[""],repeat=10);put(t,["EXPORT"]);put(t,["REQUEST"])
    # Сгенерированные листы с намеренно изменяемыми вариантами.
    t=table(d,"Сигналы",sigcols);put(t,lined(sigcols,{TEMPLATE:nservice,EXPORT:exps}))
    sr1=m1|{CHANNEL:"1",KIND:"idDI",LINK:"D001+1",TEMPLATE:"",EXPORT:exps}
    sr1[NAME]="SYNTH-DI"
    sr2={CHANNEL:"3",KIND:"idDI",LINK:"D001+3",EXPORT:exps}
    sr3=m2|{TEMPLATE:n_rs,EXPORT:exps}
    if mutation=="donor":sr1=sr1|{CAB:"FOREIGN"}
    if mutation=="alias":sr1=sr1|{ALIAS:"099"}
    if mutation=="link":sr1=sr1|{LINK:"WRONG"}
    if mutation=="slot":sr1=sr1|{SLOT:"8"}
    if mutation=="formula":sr1=sr1|{LINK:cell("#ССЫЛ!",formula="of:=1/0")}
    if mutation=="stale":sr2=sr2|{"%caption%":"СТАРЫЙ"}
    if mutation=="old":sr1=sr1|{"%caption%":"ИНОЕ"}
    if mutation=="writeformula":sr1=sr1|{"%XT%":cell("",formula='of:=""')}
    if mutation=="merged_target":
        vals=lined(sigcols,sr1)
        ix=sigcols.index("%XT%")
        c=cell();c.setAttribute("numbercolumnsspanned",2)
        vals[ix:ix+2]=[c,CoveredTableCell()]
        put(t,vals)
    elif mutation=="merged_parent":
        vals=lined(sigcols,sr1)
        c=cell(CABINET);c.setAttribute("numberrowsspanned",2)
        vals[sigcols.index(CAB)]=c
        put(t,vals)
        sr2[CAB]=CoveredTableCell()
    elif sparse:
        # Повтор двух целевых пустых полей, затем обычный caption.
        vals=lined(sigcols,sr1)
        ix=sigcols.index("%XT%");vals[ix:ix+2]=[cell(repeated=2)]
        put(t,vals)
    else:put(t,lined(sigcols,sr1))
    if mutation!="missing":put(t,lined(sigcols,sr2))
    put(t,lined(sigcols,sr3))
    if mutation=="extra":put(t,lined(sigcols,sr3))
    if mutation=="no_network":d.save(str(path));return
    t=table(d,"Сети",netcols)
    # Служебная строка сети — из nservice.
    put(t,lined(netcols,{TEMPLATE:reqref,EXPORT:expn}))
    caption=colname(netcols.index("%caption%")+1)
    nr1=m2|{CHANNEL:"1",KIND:"idDiagNet",LINK:"N002+1",TEMPLATE:reqref,EXPORT:expn,
            "%numCI%":"1","%diagNet%":"10","%cell%":f"$Сети.${caption}$5"}
    nr2={CHANNEL:"3",KIND:"idDiagNet",LINK:"N002+3",TEMPLATE:reqref,EXPORT:expn,
         LUSON:PT[LUSON],LUSO:PT[LUSO],"%diagNet%":"11","%cell%":f"$Сети.${caption}$6"}
    if mutation=="dup_port":nr2=nr2|{CHANNEL:"1"}
    if mutation=="diag":nr2=nr2|{"%diagNet%":"19"}
    if mutation=="net_old":nr2=nr2|{"%caption%":"СТАРЫЙ"}
    put(t,lined(netcols,nr1))
    if mutation!="partial_net":put(t,lined(netcols,nr2))
    d.save(str(path))


def xlsx(path, *, extra=(), no_rs=False):
    book=Workbook();s=book.active;s.title="Печать"
    for typ,slot,ch,caption in [("DI",1,1,"DI")]+([] if no_rs else [("RS-485",2,1,"Резерв")])+list(extra):
        s.append(["", "", "TAG", caption, typ, "A1", slot, ch, None,None,None,None,"XT"])
    book.save(path)


class StrictTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.ods=self.root/"TEST.ods"
        self.xlsx=self.root/"Шкаф TEST.УСО - ТБ.xlsx"
        xlsx(self.xlsx)

    def test_primary_repeat_and_zip(self):
        make_fixture(self.ods,sparse=True,shifted=2)
        original=self.ods.read_bytes()
        preview=z.fill_ods(self.ods,dry_run=True)
        self.assertEqual(preview["structure_signals"],3)
        self.assertEqual(preview["structure_networks"],2)
        self.assertEqual(preview["net_rows_matched"],1)
        self.assertEqual(self.ods.read_bytes(),original)
        self.assertFalse(list(self.root.glob("*.backup_before_fill*")))
        stats=z.fill_ods(self.ods)
        self.assertEqual((stats["rows_filled"],stats["net_rows_filled"]),(1,1))
        backup=next(self.root.glob("*.backup_before_fill*"))
        self.assertEqual(backup.read_bytes(),original)
        with ZipFile(backup) as a,ZipFile(self.ods) as b:
            self.assertEqual(a.namelist(),b.namelist())
            self.assertTrue(all(a.read(n)==b.read(n) for n in a.namelist() if n!="content.xml"))
            self.assertIsNone(b.testzip())
        after=self.ods.read_bytes()
        result=z.fill_ods(self.ods)
        self.assertEqual(result["saved"],0)
        self.assertEqual(self.ods.read_bytes(),after)
        self.assertEqual(len(list(self.root.glob("*.backup_before_fill*"))),1)

    def test_structural_hold(self):
        for mutation in ("donor","alias","link","slot","formula","template_formula","model","missing","extra","no_network","dup_port","diag","partial_net"):
            with self.subTest(mutation=mutation):
                make_fixture(self.ods,mutation=mutation)
                before=self.ods.read_bytes()
                with self.assertRaises(Hold):z.fill_ods(self.ods)
                self.assertEqual(self.ods.read_bytes(),before)
                self.assertFalse(list(self.root.glob("*.backup_before_fill*")))

    def test_merged_parent_and_covered_target(self):
        make_fixture(self.ods,mutation="merged_parent")
        self.assertEqual(z.fill_ods(self.ods,dry_run=True)["structure_signals"],3)
        make_fixture(self.ods,mutation="merged_target")
        before=self.ods.read_bytes()
        with self.assertRaises(Hold):z.fill_ods(self.ods)
        self.assertEqual(self.ods.read_bytes(),before)
        self.assertFalse(list(self.root.glob("*.backup_before_fill*")))

    def test_rs_invalid_type_slot_and_missing_coordinates(self):
        make_fixture(self.ods)
        xlsx(self.xlsx,extra=[("RS-485","3x",1,"BAD SLOT"),("RS-485",None,1,"NO SLOT"),
                                  ("RS-485",1,1,"WRONG TYPE"),("DI",2,3,"WRONG TYPE")])
        stats=z.fill_ods(self.ods)
        self.assertEqual(stats["rs_invalid_keys"],3)
        self.assertEqual(stats["net_rows_matched"],1)
        tables=Package(self.ods).load_tables()
        from io_preflight import Sheet
        net=Sheet("Сети",tables["Сети"])
        self.assertEqual(net.row(5).text(net.col("%caption%")),"Резерв")
        self.assertEqual(net.row(6).text(net.col("%caption%")),"")

    def test_old_fields_hold(self):
        for mutation in ("stale","net_old","old","writeformula"):
            with self.subTest(mutation=mutation):
                make_fixture(self.ods,mutation=mutation)
                before=self.ods.read_bytes()
                with self.assertRaises(Hold):z.fill_ods(self.ods)
                self.assertEqual(self.ods.read_bytes(),before)
        make_fixture(self.ods,mutation="old")
        stats=z.fill_ods(self.ods,overwrite_matched=True)
        self.assertEqual(stats["changed_nonempty_fields"],1)
        self.assertEqual(stats["saved"],1)

    def test_old_unmatched_never_overwritten(self):
        make_fixture(self.ods,mutation="net_old")
        before=self.ods.read_bytes()
        with self.assertRaises(Hold):z.fill_ods(self.ods,overwrite_matched=True)
        self.assertEqual(self.ods.read_bytes(),before)

    def test_rs_conflict_invalid_and_reserve(self):
        make_fixture(self.ods)
        xlsx(self.xlsx,extra=[("RS-485",2,1,"CONFLICT"),("RS-485",2,8,"BAD")])
        stats=z.fill_ods(self.ods)
        self.assertEqual(stats["rs_conflicts"],1)
        self.assertEqual(stats["rs_invalid_keys"],1)
        self.assertEqual(stats["net_rows_matched"],0)
        self.assertEqual(stats["net_ports_without_tb"],2)

    def test_structured_preview_and_hold_exit(self):
        make_fixture(self.ods)
        before=self.ods.read_bytes()
        cmd=[sys.executable,str(Path(z.__file__)),str(self.ods),"--structured-output","--dry-run"]
        proc=subprocess.run(cmd,capture_output=True,text=True,encoding="utf-8")
        self.assertEqual(proc.returncode,0,proc.stderr)
        structure=json.loads(next(x for x in proc.stdout.splitlines() if x.startswith("IO_STRUCTURE:")).split(": ",1)[1])
        preview=json.loads(next(x for x in proc.stdout.splitlines() if x.startswith("IO_PREVIEW:")).split(": ",1)[1])
        self.assertEqual(structure["structure_status"],"STRUCTURE_PASS")
        self.assertEqual(preview["net_rows_matched"],1)
        self.assertEqual(self.ods.read_bytes(),before)
        make_fixture(self.ods,mutation="link")
        before=self.ods.read_bytes()
        proc=subprocess.run(cmd,capture_output=True,text=True,encoding="utf-8")
        self.assertEqual(proc.returncode,1)
        self.assertIn("HOLD",proc.stderr)
        self.assertEqual(self.ods.read_bytes(),before)

    def test_package_failure_before_rename_keeps_original(self):
        make_fixture(self.ods)
        before=self.ods.read_bytes()
        with patch("io_package.os.replace",side_effect=OSError("test")):
            with self.assertRaises(OSError):z.fill_ods(self.ods)
        self.assertEqual(self.ods.read_bytes(),before)
        self.assertEqual(next(self.root.glob("*.backup_before_fill*")).read_bytes(),before)
        self.assertFalse(list(self.root.glob(".zapolnyator_*")))

if __name__=="__main__":unittest.main()
