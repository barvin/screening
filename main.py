import datetime
from decimal import Decimal
from glob import glob
import re
import statistics
from PyQt5.QtCore import *
from PyQt5.QtWidgets import *
from PyQt5.QtGui import *
import os
import sys
import numpy
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color
from openpyxl.styles import Font
import csv
import matplotlib.pyplot as plt


MASS_STANDARDS_FILE = "./mass_standards.xlsx"
SELECTIVE_STANDARDS_FILE = "./selective_standards.xlsx"
QC_STANDARDS_FILE = "./qc_standards.xlsx"
QC_BASE_DATA_FILE = "./qc_base_data.xlsx"
PARAMETERS_FILE = "./parameters.xlsx"
CURR_YEAR = str(datetime.datetime.today().year)
YEAR_MONTH = CURR_YEAR + "-" + str.rjust(str(datetime.datetime.today().month), 2, "0")


def get_date_from_execution(execution: str) -> str:
    numbers = execution.split("_")[0]
    if len(numbers) == 8:
        return datetime.datetime.strptime(numbers, "%d%m%Y").strftime("%d.%m")
    return datetime.datetime.strptime(numbers, "%d%m%y").strftime("%d.%m")


def get_indexes(executions1: list[str], executions2: list[str]) -> dict[str, tuple[list, list]]:
    machines = ["renata1", "renata2", "camag"]
    result = {}
    for i in range(len(executions1)):
        for machine in machines:
            if machine in executions1[i].lower():
                result.setdefault(machine, ([], []))[0].append(i)
                break
        else:
            result.setdefault("general", ([], []))[0].append(i)
    for i in range(len(executions2)):
        for machine in machines:
            if machine in executions2[i].lower():
                result.setdefault(machine, ([], []))[1].append(i)
                break
        else:
            result.setdefault("general", ([], []))[1].append(i)
    return result


def get_values(indexes, col_values, executions) -> tuple[list, list]:
    values = [col_values[idx] for idx in indexes]
    dates = [get_date_from_execution(executions[j]) for j in indexes]
    unique_dates = sorted(set(dates))
    final_values = []
    final_dates = []
    for d in unique_dates:
        values_in_date = [values[i] for i in range(len(values)) if dates[i] == d]
        value = values_in_date[1] if len(values_in_date) > 1 else values_in_date[0]
        final_dates.append(d)
        final_values.append(value)

    return final_values, final_dates


def show_qc_trends(qc_file_path: str, save_as_png: bool = False) -> None:
    qc_wb = load_workbook(qc_file_path)

    qc_1_ws = qc_wb.worksheets[0]
    cols1 = list(qc_1_ws.columns)
    executions1 = [c.value for c in cols1[0]][3:]

    qc_2_ws = qc_wb.worksheets[1]
    cols2 = list(qc_2_ws.columns)
    executions2 = [c.value for c in cols2[0]][3:]

    indexes = get_indexes(executions1, executions2)

    qc1_base, qc2_base = read_qc_base_data(QC_BASE_DATA_FILE)

    for machine, (indexes1, indexes2) in indexes.items():
        for i in range(1, len(cols1)):
            header = str(cols1[i][0].value)

            col_values1 = [c.value for c in cols1[i]][3:]
            values1, dates_raw1 = get_values(indexes1, col_values1, executions1)
            if len(values1) < 2:
                continue
            dates1 = numpy.array(dates_raw1)
            avg1 = sum(qc1_base[header]) / len(qc1_base[header])
            stdev1 = statistics.stdev(qc1_base[header])

            col_values2 = [c.value for c in cols2[i]][3:]
            values2, dates_raw2 = get_values(indexes2, col_values2, executions2)
            dates2 = numpy.array(dates_raw2)
            avg2 = sum(qc2_base[header]) / len(qc2_base[header])
            stdev2 = statistics.stdev(qc2_base[header])

            fig, axs = plt.subplots(2)

            axs[0].set_title(f"{header} (QC Level 1) - {machine}")
            axs[0].plot(dates1, [avg1] * len(values1), linestyle="dashed", color="#999")
            axs[0].plot(dates1, [avg1 - stdev1] * len(values1), linestyle="dashed", color="#AAA")
            axs[0].plot(dates1, [avg1 - 2 * stdev1] * len(values1), linestyle="dashed", color="#BBB")
            axs[0].plot(dates1, [avg1 - 3 * stdev1] * len(values1), linestyle="dashed", color="#CCC")
            axs[0].plot(dates1, [avg1 + stdev1] * len(values1), linestyle="dashed", color="#AAA")
            axs[0].plot(dates1, [avg1 + 2 * stdev1] * len(values1), linestyle="dashed", color="#BBB")
            axs[0].plot(dates1, [avg1 + 3 * stdev1] * len(values1), linestyle="dashed", color="#CCC")
            axs[0].plot(dates1, values1, marker="o")

            axs[1].set_title(f"{header} (QC Level 2) - {machine}")
            axs[1].plot(dates2, [avg2] * len(values2), linestyle="dashed", color="#999")
            axs[1].plot(dates2, [avg2 - stdev2] * len(values2), linestyle="dashed", color="#AAA")
            axs[1].plot(dates2, [avg2 - 2 * stdev2] * len(values2), linestyle="dashed", color="#BBB")
            axs[1].plot(dates2, [avg2 - 3 * stdev2] * len(values2), linestyle="dashed", color="#CCC")
            axs[1].plot(dates2, [avg2 + stdev2] * len(values2), linestyle="dashed", color="#AAA")
            axs[1].plot(dates2, [avg2 + 2 * stdev2] * len(values2), linestyle="dashed", color="#BBB")
            axs[1].plot(dates2, [avg2 + 3 * stdev2] * len(values2), linestyle="dashed", color="#CCC")
            axs[1].plot(dates2, values2, marker="o")

            year_month = os.path.basename(qc_file_path)[:-5]
            title = f"{header} - {year_month}"

            fig.canvas.manager.set_window_title(title)
            fig.tight_layout()
            fig.set_figwidth(18)
            fig.set_figheight(9)

            if save_as_png:
                dir_path = os.path.join("qc", "images", year_month, machine)
                os.makedirs(dir_path, exist_ok=True)
                plt.savefig(fname=os.path.join(dir_path, f"{header}.png"), pad_inches=0.2, bbox_inches="tight")
                plt.close()
            else:
                plt.show()

    if save_as_png:
        show_success_popup("Готово!")


def collect_data_for_avg() -> None:
    params = read_dict_from_excel(PARAMETERS_FILE)
    results1 = {}
    results2 = {}

    for base_file in glob("qc_base_data/*.csv"):
        qc_1_keys = []
        qc_lvl_1 = []
        qc_2_keys = []
        qc_lvl_2 = []
        parts = []
        with open(base_file) as csvfile:
            data = csv.reader(csvfile)
            part = []
            for row in data:
                row = "|".join(row).rstrip("|").split("|")
                if row == [""]:
                    parts.append(part)
                    part = []
                else:
                    part.append(row)
            if len(part) > 0:
                parts.append(part)
        for part in parts:
            if len(part) == 0 or "blank" in part[1][0].lower():
                continue
            if any([indicator in part[1][0] for indicator in params["QC Level 1 indicators"].split(",")]):
                qc_1_keys = list(part[0])[1:]
                for row in part[1:]:
                    qc_lvl_1.append(list(row)[1:])
            elif any([indicator in part[1][0] for indicator in params["QC Level 2 indicators"].split(",")]):
                qc_2_keys = list(part[0])[1:]
                for row in part[1:]:
                    qc_lvl_2.append(list(row)[1:])
        if not qc_1_keys:
            show_error_popup(f"Не знайдено QC рівень 1 ({params["QC Level 1 indicators"]}) у файлі: {base_file}")
            return
        if not qc_2_keys:
            show_error_popup(f"Не знайдено QC рівень 2 ({params["QC Level 2 indicators"]}) у файлі: {base_file}")
            return
        
        for qc_row in qc_lvl_1:
            for i in range(len(qc_row)):
                results1.setdefault(qc_1_keys[i], []).append(qc_row[i])
        for qc_row in qc_lvl_2:
            for i in range(len(qc_row)):
                results2.setdefault(qc_2_keys[i], []).append(qc_row[i])

    wb = Workbook()
    ws1 = wb.worksheets[0]
    ws1.title = "QC_1"
    for key, values in results1.items():
        ws1.append([key] + [float(v) for v in values])
    ws2 = wb.create_sheet("QC_2")
    for key, values in results2.items():
        ws2.append([key] + [float(v) for v in values])
    wb.save(QC_BASE_DATA_FILE)
    show_success_popup("Готово!")


def read_minmax_dicts(file_name: str):
    wb = load_workbook(file_name)
    for ws in wb.worksheets:
        result = {}
        for row in ws.iter_rows():
            if row[0].value is not None and str(row[0].value) != "":
                result[row[0].value] = dict(max=row[1].value, min=row[2].value)
        yield result


def read_dict_from_excel(file_name: str) -> dict:
    wb = load_workbook(file_name)
    ws = wb.worksheets[0]
    result = {}
    for row in ws.iter_rows():
        result[row[0].value] = row[1].value
    return result


def read_qc_base_data(file_name: str) -> tuple[dict, dict]:
    wb = load_workbook(file_name)
    result1 = {}
    for row in wb.worksheets[0].iter_rows():
        result1[row[0].value] = [c.value for c in row[1:]]
    result2 = {}
    for row in wb.worksheets[1].iter_rows():
        result2[row[0].value] = [c.value for c in row[1:]]
    return result1, result2


def missing_external_files() -> list:
    return [
        name
        for name in [MASS_STANDARDS_FILE, SELECTIVE_STANDARDS_FILE, QC_STANDARDS_FILE, PARAMETERS_FILE]
        if not os.path.exists(name)
    ]


def adopt_for_file_name(name: str) -> str:
    return re.sub(r"\/|\\|\:|*|?|\"|\<|\>|\||\’|\'|\.", "_", name)


def show_error_popup(text: str):
    msg = QMessageBox()
    msg.setWindowTitle("Помилка")
    msg.setText(text)
    msg.setIcon(QMessageBox.Warning)
    msg.exec()


def show_success_popup(text: str):
    msg = QMessageBox()
    msg.setWindowTitle("Чудово")
    msg.setText(text)
    msg.setIcon(QMessageBox.Information)
    msg.exec()


def simple_cell(ws, value: str) -> Cell:
    cell = Cell(ws, value=value)
    cell.fill = PatternFill(fill_type=None)
    return cell


def highlighted_cell(ws, value: str) -> Cell:
    cell = Cell(ws, value=value)
    cell.fill = PatternFill(fill_type="solid", fgColor=Color(indexed=47))
    return cell


def str_cut(value) -> str:
    result = str(value)
    if "." in result and result.index(".") < len(result) - 4:
        result = result[: result.index(".") + 4]
    return result


def calculate(rel: str, kids_row: dict) -> float:
    if "/" not in rel:
        return sum(list(map(lambda x: kids_row[x], rel.split("+"))))

    first, second = rel.split("/")

    if first.startswith("("):
        result = sum(list(map(lambda x: kids_row[x], first[1:-1].split("+"))))
    else:
        result = kids_row[first]

    if second.startswith("("):
        result = result / sum(list(map(lambda x: kids_row[x], second[1:-1].split("+"))))
    else:
        result = result / kids_row[second]

    return result


class Calculation:
    data_file_main = ""
    data_file_is = ""
    year_month = None

    def showOverwritePopup(self):
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Information)
        msg.setText("Перезаписати файл?")
        msg.setWindowTitle("Файл вже існує")
        msg.setStandardButtons(QMessageBox.Yes | QMessageBox.No)
        msg.buttonClicked.connect(self.onMessageButtonClick)
        msg.exec_()

    def onMessageButtonClick(self, button: QToolButton):
        if button.text() == "&Yes":
            self.wb.save(self.result_file_path)
            self.addQcRows()

    def addQcRows(self):
        os.makedirs("qc", exist_ok=True)
        qc_file_path = os.path.join("qc", "%s.xlsx" % self.year_month)
        if os.path.exists(qc_file_path):
            qc_wb = load_workbook(qc_file_path)

            qc_1_ws = qc_wb.worksheets[0]
            row1 = [c.value for c in list(qc_1_ws.rows)[0]]
            if row1[1:] != self.qc_1_keys[1:]:
                show_error_popup(
                    "QC_1 метаболіти у файлі %s і у %s відрізняються." % (qc_file_path, self.data_file_main)
                )
                return
            qc_1_std = {}
            row2 = [c.value for c in list(qc_1_ws.rows)[1]]
            row3 = [c.value for c in list(qc_1_ws.rows)[2]]
            for i in range(1, len(row1)):
                if row1[i] is not None and row1[i] != "":
                    qc_1_std[row1[i]] = dict(max=row2[i], min=row3[i])

            qc_2_ws = qc_wb.worksheets[1]
            row1 = [c.value for c in list(qc_2_ws.rows)[0]]
            if row1[1:] != self.qc_2_keys[1:]:
                show_error_popup(
                    "QC_2 метаболіти у файлі %s і у %s відрізняються." % (qc_file_path, self.data_file_main)
                )
                return
            qc_2_std = {}
            row2 = [c.value for c in list(qc_2_ws.rows)[1]]
            row3 = [c.value for c in list(qc_2_ws.rows)[2]]
            for i in range(1, len(row1)):
                if row1[i] is not None and row1[i] != "":
                    qc_2_std[row1[i]] = dict(max=row2[i], min=row3[i])
        else:
            qc_wb = Workbook()
            qc_1_std, qc_2_std = read_minmax_dicts(QC_STANDARDS_FILE)
            qc_1_ws = qc_wb.worksheets[0]
            qc_1_ws.title = "QC_1"
            qc_1_ws.append(self.qc_1_keys)
            row2 = [""]
            row3 = [""]
            for key in self.qc_1_keys[1:]:
                if key in qc_1_std:
                    row2.append(qc_1_std[key]["max"])
                    row3.append(qc_1_std[key]["min"])
                else:
                    row2.append("")
                    row3.append("")
            qc_1_ws.append(row2)
            qc_1_ws.append(row3)
            for cell in qc_1_ws["1:1"]:
                cell.font = Font(bold=True)
            for cell in qc_1_ws["2:2"]:
                cell.font = Font(bold=True)
            for cell in qc_1_ws["3:3"]:
                cell.font = Font(bold=True)

            qc_2_ws = qc_wb.create_sheet("QC_2")
            qc_2_ws.append(self.qc_2_keys)
            row2 = [""]
            row3 = [""]
            for key in self.qc_2_keys[1:]:
                if key in qc_2_std:
                    row2.append(qc_2_std[key]["max"])
                    row3.append(qc_2_std[key]["min"])
                else:
                    row2.append("")
                    row3.append("")
            qc_2_ws.append(row2)
            qc_2_ws.append(row3)
            for cell in qc_2_ws["1:1"]:
                cell.font = Font(bold=True)
            for cell in qc_2_ws["2:2"]:
                cell.font = Font(bold=True)
            for cell in qc_2_ws["3:3"]:
                cell.font = Font(bold=True)

        for line in self.qc_lvl_1:
            for r in range(4, qc_1_ws.max_row + 1):
                if qc_1_ws.cell(r, 1).value == line[0]:
                    for i in range(1, len(line)):
                        qc_1_ws.cell(r, i + 1).value = float(line[i])
                        if (
                            qc_1_std[self.qc_1_keys[i]]["max"] is not None
                            and qc_1_std[self.qc_1_keys[i]]["max"] < float(line[i])
                            or qc_1_std[self.qc_1_keys[i]]["min"] is not None
                            and qc_1_std[self.qc_1_keys[i]]["min"] > float(line[i])
                        ):
                            qc_1_ws.cell(r, i + 1).fill = PatternFill(fill_type="solid", fgColor=Color(indexed=47))
                        else:
                            qc_1_ws.cell(r, i + 1).fill = PatternFill(fill_type=None)
                    break
            else:
                row = [line[0]]
                for i in range(1, len(line)):
                    if (
                        qc_1_std[self.qc_1_keys[i]]["max"] is not None
                        and qc_1_std[self.qc_1_keys[i]]["max"] < float(line[i])
                        or qc_1_std[self.qc_1_keys[i]]["min"] is not None
                        and qc_1_std[self.qc_1_keys[i]]["min"] > float(line[i])
                    ):
                        row.append(highlighted_cell(qc_1_ws, float(line[i])))
                    else:
                        row.append(simple_cell(qc_1_ws, float(line[i])))
                qc_1_ws.append(row)

        for line in self.qc_lvl_2:
            for r in range(4, qc_2_ws.max_row + 1):
                if qc_2_ws.cell(r, 1).value == line[0]:
                    for i in range(1, len(line)):
                        qc_2_ws.cell(r, i + 1).value = float(line[i])
                        if (
                            qc_2_std[self.qc_2_keys[i]]["max"] is not None
                            and qc_2_std[self.qc_2_keys[i]]["max"] < float(line[i])
                            or qc_2_std[self.qc_2_keys[i]]["min"] is not None
                            and qc_2_std[self.qc_2_keys[i]]["min"] > float(line[i])
                        ):
                            qc_2_ws.cell(r, i + 1).fill = PatternFill(fill_type="solid", fgColor=Color(indexed=47))
                        else:
                            qc_2_ws.cell(r, i + 1).fill = PatternFill(fill_type=None)
                    break
            else:
                row = [line[0]]
                for i in range(1, len(line)):
                    if (
                        qc_2_std[self.qc_2_keys[i]]["max"] is not None
                        and qc_2_std[self.qc_2_keys[i]]["max"] < float(line[i])
                        or qc_2_std[self.qc_2_keys[i]]["min"] is not None
                        and qc_2_std[self.qc_2_keys[i]]["min"] > float(line[i])
                    ):
                        row.append(highlighted_cell(qc_2_ws, float(line[i])))
                    else:
                        row.append(simple_cell(qc_2_ws, float(line[i])))
                qc_2_ws.append(row)
        qc_wb.save(qc_file_path)
        show_qc_trends(qc_file_path)

    def generate_results(self, is_mass: bool):
        std_mb, std_rel, std_is = read_minmax_dicts(MASS_STANDARDS_FILE if is_mass else SELECTIVE_STANDARDS_FILE)
        params = read_dict_from_excel(PARAMETERS_FILE)

        self.qc_1_keys = []
        self.qc_lvl_1 = []
        self.qc_2_keys = []
        self.qc_lvl_2 = []
        kids_keys = []
        kids_data = []
        parts = []
        with open(self.data_file_main) as csvfile:
            data = csv.reader(csvfile)
            part = []
            for row in data:
                row = "|".join(row).rstrip("|").split("|")
                if row == [""]:
                    parts.append(part)
                    part = []
                else:
                    part.append(row)
            if len(part) > 0:
                parts.append(part)
        for part in parts:
            if len(part) == 0:
                continue
            # Find the first non-blank row to identify the part type
            first_data_row = next((r for r in part[1:] if "blank" not in r[0].lower()), None)
            if first_data_row is None:
                continue
            if any([indicator in first_data_row[0] for indicator in params["QC Level 1 indicators"].split(",")]):
                self.qc_1_keys = list(part[0])
                if self.year_month is None:
                    if re.match("\\d{6}_", first_data_row[0][:8]):
                        self.year_month = "20" + first_data_row[0][4:6] + "-" + first_data_row[0][2:4]
                    else:
                        self.year_month = YEAR_MONTH
                for row in part[1:]:
                    if "blank" in row[0].lower():
                        continue
                    self.qc_lvl_1.append(list(row))
            elif any([indicator in first_data_row[0] for indicator in params["QC Level 2 indicators"].split(",")]):
                self.qc_2_keys = list(part[0])
                for row in part[1:]:
                    if "blank" in row[0].lower():
                        continue
                    self.qc_lvl_2.append(list(row))
            else:
                keys = list(part[0])
                kids_keys.append(keys)
                kids_rows = {}
                for row in part[1:]:
                    if "blank" in row[0].lower():
                        continue
                    kids_rows[row[0]] = {}
                    for i in range(1, len(keys)):
                        try:
                            kids_rows[row[0]][keys[i]] = float(row[i])
                        except ValueError:
                            print(row)
                kids_data.append(kids_rows)

        kids_is_keys = []
        with open(self.data_file_is) as csvfile:
            data = csv.reader(csvfile)
            for row in data:
                if (
                    len(row) == 0
                    or "blank" in row[0].lower()
                    or any([indicator[:-1] in row[0] for indicator in params["QC Level 1 indicators"].split(",")])
                ):
                    continue
                if row[0] == "":
                    kids_is_keys = list(row)
                else:
                    for kids_rows in kids_data:
                        if row[0] in kids_rows:
                            for i in range(1, len(kids_is_keys)):
                                kids_rows[row[0]][kids_is_keys[i]] = Decimal(row[i])

        relations = list(std_rel.keys())
        for kids_rows in kids_data:
            for rel in relations:
                try:
                    if rel == "ACs/Cit":
                        for kid_id in kids_rows.keys():
                            kids_rows[kid_id][rel] = (
                                kids_rows[kid_id]["C0"]
                                + kids_rows[kid_id]["C2"]
                                + kids_rows[kid_id]["C3"]
                                + kids_rows[kid_id]["C16"]
                                + kids_rows[kid_id]["C18:1"]
                            ) / kids_rows[kid_id]["Cit"]
                    else:
                        for kid_id in kids_rows.keys():
                            kids_rows[kid_id][rel] = calculate(rel, kids_rows[kid_id])
                except KeyError:
                    pass

        self.wb = Workbook()
        for i in range(len(kids_keys)):
            if i == 0:
                ws = self.wb.active
                ws.title = "Results_1"
            else:
                ws = self.wb.create_sheet("Results_%s" % (i + 1))
            header = ["", "", ""] + kids_keys[i][1:] + [""] + relations + kids_is_keys
            ws.append(header)

            max_row = ["", "", ""]
            for key in kids_keys[i][1:]:
                max_row.append(std_mb[key]["max"] if key in std_mb else "")
            max_row.append("")
            for key in relations:
                max_row.append(std_rel[key]["max"] if key in std_rel else "")
            max_row.append("")
            for key in kids_is_keys[1:]:
                max_row.append(std_is[key]["max"] if key in std_is else "")
            ws.append(max_row)

            min_row = ["", "", ""]
            for key in kids_keys[i][1:]:
                min_row.append(std_mb[key]["min"] if key in std_mb else "")
            min_row.append("")
            for key in relations:
                min_row.append(std_rel[key]["min"] if key in std_rel else "")
            min_row.append("")
            for key in kids_is_keys[1:]:
                min_row.append(std_is[key]["min"] if key in std_is else "")
            ws.append(min_row)

            index = 1
            for kid_id, kid_row in kids_data[i].items():
                result_cell = Cell(ws, value="🙂")
                result_cell.font = Font(color="00339966")
                row = [index, kid_id, result_cell]
                result = []
                for key in kids_keys[i][1:]:
                    if key in std_mb and std_mb[key]["min"] is not None and kid_row[key] < std_mb[key]["min"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬇")
                    elif key in std_mb and std_mb[key]["max"] is not None and kid_row[key] > std_mb[key]["max"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬆")
                    else:
                        row.append(kid_row[key])
                row.append("")
                for key in relations:
                    if key not in kid_row:
                        continue
                    
                    if key in std_rel and std_rel[key]["min"] is not None and kid_row[key] < std_rel[key]["min"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬇")
                    elif key in std_rel and std_rel[key]["max"] is not None and kid_row[key] > std_rel[key]["max"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬆")
                    else:
                        row.append(kid_row[key])
                row.append("")
                for key in kids_is_keys[1:]:
                    if key not in kid_row:
                        continue

                    if key in std_is and std_is[key]["min"] is not None and kid_row[key] < std_is[key]["min"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬇")
                    elif key in std_is and std_is[key]["max"] is not None and kid_row[key] > std_is[key]["max"]:
                        row.append(highlighted_cell(ws, kid_row[key]))
                        result.append(key + " " + str_cut(kid_row[key]) + "⬆")
                    else:
                        row.append(kid_row[key])
                if len(result) > 0:
                    row[2] = ", ".join(result)
                ws.append(row)
                index += 1

            ws.column_dimensions["B"].width = 25

            for cell in ws["1:1"]:
                cell.font = Font(bold=True)
            for cell in ws["2:2"]:
                cell.font = Font(bold=True)
            for cell in ws["3:3"]:
                cell.font = Font(bold=True)

        file_name = os.path.basename(self.data_file_main).replace(".csv", ".xlsx")
        dir_name = "mass" if is_mass else "selective"
        self.result_file_path, done = QInputDialog.getText(
            None,
            "Результат",
            "Файл результату:\t\t\t\t\t\t\t",
            text="%s\\%s\\%s" % (dir_name, self.year_month, file_name),
        )
        if done:
            os.makedirs(os.path.join(dir_name, self.year_month), exist_ok=True)
            if os.path.exists(self.result_file_path):
                self.showOverwritePopup()
            else:
                self.wb.save(self.result_file_path)
                self.addQcRows()
                show_success_popup("Результати успішно згенеровані.")


class QHSeparationLine(QFrame):
    def __init__(self):
        super().__init__()
        self.setMinimumWidth(1)
        self.setFixedHeight(20)
        self.setFrameShape(QFrame.HLine)
        self.setFrameShadow(QFrame.Sunken)
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Minimum)
        return


class MassScreeningText(QLabel):
    def __init__(self):
        super().__init__()
        self.setText("Перетягніть 2 CSV файла результатів МАСОВОГО скринінгу сюди...")
        self.setAcceptDrops(True)
        self.setFont(QFont("Arial", 11))

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        if len(event.mimeData().urls()) != 2:
            show_error_popup("Очікується 2 файли. Отримано: %s." % len(event.mimeData().urls()))
            return

        calc = Calculation()
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        calc.data_file_main = files[0] if not files[0].lower().endswith("is.csv") else files[1]
        calc.data_file_is = files[0] if files[0].lower().endswith("is.csv") else files[1]

        if not calc.data_file_main.endswith(".csv") or not calc.data_file_is.endswith(".csv"):
            show_error_popup("Очікується 2 CSV файли.")
            return

        calc.generate_results(True)


class SelectiveScreeningText(QLabel):
    def __init__(self):
        super().__init__()
        self.setText("Перетягніть 2 CSV файла результатів СЕЛЕКТИВНОГО скринінгу сюди...")
        self.setAcceptDrops(True)
        self.setFont(QFont("Arial", 11))

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        if len(event.mimeData().urls()) != 2:
            show_error_popup("Очікується 2 файли. Отримано: %s." % len(event.mimeData().urls()))
            return

        calc = Calculation()
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        calc.data_file_main = files[0] if not files[0].lower().endswith("is.csv") else files[1]
        calc.data_file_is = files[0] if files[0].lower().endswith("is.csv") else files[1]

        if not calc.data_file_main.endswith(".csv") or not calc.data_file_is.endswith(".csv"):
            show_error_popup("Очікується 2 CSV файли.")
            return

        calc.generate_results(False)


class QcTrendsLine(QHBoxLayout):
    def __init__(self) -> None:
        super().__init__()
        self.setAlignment(Qt.AlignLeft)

        group_label = QLabel(text="QC графіки за місяць:")
        group_label.setStyleSheet("font-size: 11px;")
        self.addWidget(group_label)

        items = [os.path.basename(path)[:-5] for path in glob("qc/*.xlsx")]
        self.qc_combobox = QComboBox()
        self.qc_combobox.addItems(items)
        self.addWidget(self.qc_combobox)

        button = QPushButton("Показати")
        button.setFixedWidth(120)
        button.clicked.connect(lambda: show_qc_trends(os.path.join("qc", "%s.xlsx" % self.qc_combobox.currentText())))
        self.addWidget(button)

        button2 = QPushButton("Зберегти як зображення")
        button2.setFixedWidth(180)
        button2.clicked.connect(
            lambda: show_qc_trends(os.path.join("qc", "%s.xlsx" % self.qc_combobox.currentText()), save_as_png=True)
        )
        self.addWidget(button2)


class QcTrendsLine2(QHBoxLayout):
    def __init__(self) -> None:
        super().__init__()
        self.setAlignment(Qt.AlignLeft)

        button = QPushButton("Зібрати дані для середніх значень з папки qc_base_data")
        button.setFixedWidth(310)
        button.clicked.connect(collect_data_for_avg)
        self.addWidget(button)


class LabWindow(QWidget):
    def __init__(self):
        QWidget.__init__(self)

        self.setWindowTitle("Скринінг")
        self.setAcceptDrops(True)
        self.setMinimumSize(540, 480)

        self.layout = QVBoxLayout()
        self.setLayout(self.layout)
        self.layout.addWidget(MassScreeningText(), alignment=Qt.AlignHCenter)
        self.layout.addWidget(QHSeparationLine())
        self.layout.addWidget(SelectiveScreeningText(), alignment=Qt.AlignHCenter)
        self.layout.addWidget(QHSeparationLine())
        self.layout.addLayout(QcTrendsLine())
        self.layout.addLayout(QcTrendsLine2())


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    missing_files = missing_external_files()
    if len(missing_files) == 0:
        ui = LabWindow()
        ui.show()
    else:
        show_error_popup("Не знайдено поряд такі файли:\n- %s" % "\n- ".join(missing_files))
    sys.exit(app.exec_())
