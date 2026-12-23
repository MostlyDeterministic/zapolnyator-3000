"""Строгий совместный план заполнения «Сигналы»/«Сети»."""
from __future__ import annotations

from collections import defaultdict
import json
import re

from io_package import Hold, Package, sha
from io_preflight import verify_structure, attr, value, require, clean


def fill_strict(z, ods_path, *, dry_run=False, overwrite_matched=False,
                on_backup_created=None, on_preview=None):
    pkg=Package(ods_path)
    tables=pkg.load_tables()
    gate=verify_structure(tables,z)
    files_before={p:sha(p) for p in ods_path.parent.rglob("*.xlsx") if not p.name.startswith("~$")}
    def check_inputs():
        current={p:sha(p) for p in ods_path.parent.rglob("*.xlsx") if not p.name.startswith("~$")}
        require(current==files_before,"Комплект XLSX изменился после начала проверки")
    records=[]
    index,build_stats,xlsx_modules,display,duplicates=z.build_xlsx_index(ods_path.parent,records,include_incomplete_rs=True)
    require(not build_stats.get("xlsx_open_errors") and not build_stats.get("xlsx_without_print_sheet"),
            "Не все XLSX прочитаны с листом «Печать»; проверьте комплект ТБ")
    inventory=z.collect_module_inventory(tables["Модули"])
    require(inventory is not None and len(inventory)==gate.modules,"Инвентарь диагностики не согласован с gate")
    physical=set(inventory)
    require(set(display) <= {key[0] for key in physical}, "В комплекте XLSX есть шкаф, отсутствующий в физическом инвентаре")
    sigkeys={key for _,key,_ in gate.signals if key}
    sigmods={(key[0],key[1],key[2]) for _,key,_ in gate.signals if key}
    sigmods.update((key[0],key[1],key[2]) for _,key,_ in gate.networks)
    missing_cabinets={key[0] for key in sigmods}-set(display)
    require(not missing_cabinets,"Нет ТБ для шкафов с целевыми строками: "+", ".join(sorted(missing_cabinets)))
    issues,blocked,rs_valid=z.diagnose_channels(records,tables,inventory,physical,sigkeys,index)
    stats=defaultdict(int)
    stats.update(build_stats)
    stats.update(structure_status="STRUCTURE_PASS",structure_signals=len(gate.signals),
        structure_networks=len(gate.networks),structure_cabinets=gate.cabinets,
        structure_racks=gate.racks,structure_slots=gate.physical_slots,
        xlsx_modules_total=len(xlsx_modules),ods_modules_total=len(sigmods),physical_modules_total=len(physical),
        missing_modules=sorted(xlsx_modules-physical),cabinet_display_names=display,
        duplicate_details=duplicates,channel_issues=issues,
        channel_counts={cat:sum(i["category"]==cat for i in issues) for cat in z.CHANNEL_CATEGORIES},
        channel_blocked_keys=blocked,usable_index_rows=len(index),
        rs_channels_total=sum(rec.kind=="RS" for rec in records),rs_channels_valid=rs_valid)
    # Не выбираем первый из конфликтующих RS. Ошибочный first-wins ключ также не продвигаем.
    rs_records=defaultdict(list)
    rs_without_key=[]
    for rec in records:
        if rec.kind=="RS":
            if rec.key is None:
                rs_without_key.append(rec)
            else:
                rs_records[rec.key].append(rec)
    net_keys={key for _,key,_ in gate.networks}
    invalid_rs={(i["file"],i["row"]) for i in issues if i["signal_kind"]=="RS"}
    rs_index={}
    rs_issues=[]
    for key,recs in rs_records.items():
        labels=", ".join(f"{r.path}, Печать:{r.row}" for r in recs)
        if len(recs)!=1:
            stats["rs_conflicts"]+=1
            rs_issues.append(f"RS, конфликт {key[0]} {key[1]}.{key[2]}/{key[3]}: {labels}")
            continue
        rec=recs[0]
        if (rec.path,rec.row) in invalid_rs or key not in index or not re.fullmatch(r"[0-9]+",rec.raw_slot):
            stats["rs_invalid_keys"]+=1
            rs_issues.append(f"RS, исключён ключ {key[0]} {key[1]}.{key[2]}/{key[3]}: {labels}")
            continue
        if key not in net_keys:
            stats["rs_without_pair"]+=1
            rs_issues.append(f"RS, нет порта ИО {key[0]} {key[1]}.{key[2]}/{key[3]}: {labels}")
            continue
        rs_index[key]=(z.normalize_cell_text_for_ods(rec.terminal),z.normalize_cell_text_for_ods(rec.caption))
    for rec in rs_without_key:
        stats["rs_invalid_keys"]+=1
        rs_issues.append(f"RS, нет полного ключа: {rec.path}, Печать:{rec.row}")
    # Данные с пустыми полями координат отмечает существующий индекс только
    # если физическая часть распознана; для RS собираем отдельные неполные строки.
    stats["rs_input_keys_without_port"]=len(set(rs_records)-net_keys)
    stats["rs_unique_keys"]=len(rs_records)
    stats["rs_matched"]=len(rs_index)
    stats["rs_issues"]=rs_issues
    updates={}
    expected_values={}
    target_issues=[]
    stale=0
    conflicts=0

    def plan(sheet,row,cols,found):
        nonlocal stale,conflicts
        changed=False
        for marker,col in cols.items():
            raw=value(row.cell(col))
            clean(raw,f"{sheet} {row.number} {marker}")
            # Даже пустой формульный кэш нельзя считать ручным полем.
            require(not attr(row.cell(col),"formula"),f"{sheet}, строка {row.number}: {marker} — формула")
            if found is None:
                if raw:
                    stale+=1
                    target_issues.append(f"{sheet}, строка {row.number}, {marker}: старое значение без соответствия {raw!r}")
                continue
            new=found[marker]
            expected_values[sheet,row.number,col]=new
            if raw==new:
                continue
            if raw:
                conflicts+=1
                target_issues.append(f"{sheet}, строка {row.number}, {marker}: {raw!r} → {new!r}")
            updates[sheet,row.number,col]=new
            changed=True
        return changed

    for row,key,kind in gate.signals:
        if kind=="DIAG":
            stats["rows_skipped_diag"]+=1
            continue
        if key is None:
            stats["rows_skipped_no_type"]+=1
            plan("Сигналы",row,gate.signal_columns,None)
            continue
        found=index.get(key)
        if found is None:
            stats["rows_not_found"]+=1
            plan("Сигналы",row,gate.signal_columns,None)
            continue
        xt,tag,caption=found
        payload={"%XT%":z.normalize_cell_text_for_ods(xt),
            "%ID%":z.normalize_tag_value_for_r(z.normalize_cell_text_for_ods(tag)),
            "%caption%":z.normalize_cell_text_for_ods(caption)}
        stats["rows_filled"]+=1
        stats["rows_changed"]+=int(plan("Сигналы",row,gate.signal_columns,payload))
    for row,key,kind in gate.networks:
        found=rs_index.get(key)
        if found is None:
            stats["net_ports_without_tb"]+=1
            rs_issues.append(f"Сети, строка {row.number}: без однозначной ТБ {key[0]} {key[1]}.{key[2]}/{key[3]}")
            plan("Сети",row,gate.network_columns,None)
            continue
        stats["net_rows_matched"]+=1
        stats["net_rows_changed"]+=int(plan("Сети",row,gate.network_columns,
                                          {"%XT%":found[0],"%caption%":found[1]}))
    check_inputs()
    stats["target_issues"]=target_issues
    stats["old_unmatched_fields"]=stale
    stats["changed_nonempty_fields"]=conflicts
    stats["planned_cells"]=len(updates)
    stats["dry_run"]=dry_run
    stats["hold"]=bool(stale or (conflicts and not overwrite_matched))
    if on_preview is not None:
        on_preview(stats)
    if stats["hold"]:
        raise Hold("Старые непустые значения без пары или изменение заполненных полей. "
                   "Проверьте preview; --overwrite-matched разрешает только изменения при точном соответствии. "
                   "Старые поля без пары требуют ручного решения.")
    # Проверяем возможность записи, в том числе в dry-run, без создания файла.
    if dry_run:
        pkg.modified_content(updates)
        require(sha(ods_path)==pkg.original_hash,"ODS изменился с начала чтения")
        return stats
    def backup():
        check_inputs()
        p=z.create_timestamped_backup(ods_path)
        stats["backup_created"]=1
        stats["backup_path"]=str(p)
        if on_backup_created is not None:on_backup_created(p)
    def verify(path):
        test=Package(path)
        g=verify_structure(test.load_tables(),z)
        require(len(g.signals)==len(gate.signals) and len(g.networks)==len(gate.networks),"QC: изменена структура ИО")
        actual_rows={("Сигналы",r.number):r for r,_,_ in g.signals}
        actual_rows.update({("Сети",r.number):r for r,_,_ in g.networks})
        for (sheet,row,col),expected in expected_values.items():
            require(value(actual_rows[sheet,row].cell(col))==expected,f"QC: {sheet} {row}, колонка {col}: неверное значение")
    stats["saved"]=int(pkg.save(updates,backup,verify))
    stats["net_rows_filled"]=stats["net_rows_changed"] if stats["saved"] else 0
    return stats


def print_preview(stats, structured_output=False):
    if structured_output:
        structure={key:stats[key] for key in ("structure_status","structure_cabinets","structure_racks",
            "physical_modules_total","structure_slots","structure_signals","structure_networks")}
        preview={key:stats[key] for key in ("rows_filled","rows_changed","net_rows_matched","net_rows_changed",
            "net_ports_without_tb","rs_conflicts","rs_input_keys_without_port","rs_invalid_keys",
            "planned_cells","old_unmatched_fields","changed_nonempty_fields","hold")}
        print("IO_STRUCTURE: "+json.dumps(structure,ensure_ascii=False),flush=True)
        print("IO_PREVIEW: "+json.dumps(preview,ensure_ascii=False),flush=True)
        for group in ("rs_issues","target_issues"):
            for issue in stats[group]:
                print("IO_ISSUE: "+json.dumps({"category":group,"message":issue},ensure_ascii=False),flush=True)
        return
    print(f"STRUCTURE_PASS: Шкафы {stats['structure_cabinets']}, Корзины {stats['structure_racks']}, "
          f"Модули {stats['physical_modules_total']}/{stats['structure_slots']} позиций",flush=True)
    print(f"Структура: Сигналы {stats['structure_signals']}; Сети {stats['structure_networks']}",flush=True)
    print(f"Сигналы: совпало {stats['rows_filled']}, к изменению {stats['rows_changed']}",flush=True)
    print(f"Сети: совпало {stats['net_rows_matched']}, к изменению {stats['net_rows_changed']}, "
          f"без однозначной ТБ {stats['net_ports_without_tb']}, конфликтов RS {stats['rs_conflicts']}, "
          f"RS без порта {stats['rs_input_keys_without_port']}, исключено RS {stats['rs_invalid_keys']}",flush=True)
    for issue in stats["rs_issues"]+stats["target_issues"]:
        print("[ПРЕДУПРЕЖДЕНИЕ] "+issue,flush=True)
    print(f"Предварительно: {stats['planned_cells']} ячеек; старых без пары {stats['old_unmatched_fields']}; "
          f"непустых к замене {stats['changed_nonempty_fields']}",flush=True)
