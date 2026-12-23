import re
import ast
import xlwings as xw
from datetime import datetime
from itertools import product
from PySide6.QtGui import QIcon
from openpyxl import Workbook
from dynamictable import DynamicTable
from PySide6.QtCore import QStandardPaths
from collections import Counter
from PySide6.QtWidgets import QWidget, QPushButton, QVBoxLayout, QFileDialog, QComboBox, QTabWidget, QHBoxLayout, \
    QMessageBox, QTableWidgetItem, QApplication, QSizePolicy


class Widget(QWidget):

    def __init__(self,logged_session):
        super().__init__()

        self.setWindowTitle('appName')
        self.setWindowIcon(QIcon('icon.ico'))
        self.setMinimumSize(570, 150)

        tab_widget = QTabWidget(self)

        self.logged_session = logged_session

        ######################################## Generate TAB #####################################
        generate_widget = QWidget()

        self.dropdown = QComboBox()
        self.dropdown.addItems(["New Site", "New Band", "TDD MiMo", "UCELL Status", "LST CELL", "Alarms Template", "Boards Count"])
        self.dropdown.setFixedWidth(200)

        self.generatingTable = DynamicTable()
        self.generatingTable.setRowCount(3)
        self.generatingTable.setColumnCount(5)
        self.generatingTable.setHorizontalHeaderLabels(["Site Code", "CoMPT name", "3G name", "RNCs", "BSCs"])

        self.fill_button_tab1 = QPushButton('Get sites info')
        self.fill_button_tab1.clicked.connect(self.fill_clicked)
        self.fill_button_tab1.setFixedSize(95, 25)

        clear_button_tab1 = QPushButton('Clear table')
        clear_button_tab1.clicked.connect(self.generatingTable.clearContents)
        clear_button_tab1.setFixedSize(90, 25)

        self.generate_button = QPushButton('Generate')
        self.generate_button.clicked.connect(self.generate_clicked)

        tab1_hlayout = QHBoxLayout()
        tab1_hlayout.addWidget(self.fill_button_tab1)
        tab1_hlayout.addWidget(clear_button_tab1)
        tab1_hlayout.addWidget(self.dropdown)
        tab1_layout = QVBoxLayout()
        tab1_layout.addLayout(tab1_hlayout)
        tab1_layout.addWidget(self.generatingTable)
        tab1_layout.addWidget(self.generate_button)
        generate_widget.setLayout(tab1_layout)

        ############################################################################################

        ######################################## BulkReplace TAB ###################################

        replace_widget = QWidget()

        self.replacingTable = DynamicTable()
        self.replacingTable.setRowCount(3)
        self.replacingTable.setColumnCount(2)
        self.replacingTable.setHorizontalHeaderLabels(["Old", "New"])

        clear_button_tab2 = QPushButton('Clear table')
        clear_button_tab2.clicked.connect(self.replacingTable.clearContents)
        clear_button_tab2.setFixedSize(90, 25)

        self.replace_button_tab2 = QPushButton('Replace')
        self.replace_button_tab2.clicked.connect(self.replace_clicked)

        tab2_layout = QVBoxLayout()
        tab2_layout.addWidget(clear_button_tab2)
        tab2_layout.addWidget(self.replacingTable)
        tab2_layout.addWidget(self.replace_button_tab2)
        replace_widget.setLayout(tab2_layout)

        ###########################################################################################

        tab_widget.addTab(generate_widget, "Generate")
        tab_widget.addTab(replace_widget, "Bulk Replace")

        layout = QVBoxLayout()
        layout.addWidget(tab_widget)
        self.setLayout(layout)


    def generate_clicked(self):

        now = datetime.now()
        raw_time = now.strftime("%Y%m%d_%H%M%S")

        site_codes = []
        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 0)
            if item:
                site_codes.append(item.text())

        site_names = []
        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 1)
            if item:
                site_names.append(item.text())

        umts_names = []
        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 2)
            if item:
                umts_names.append(item.text())

        RNC_names = []
        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 3)
            if item:
                RNC_names.append(item.text())

        BSC_names = []
        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 4)
            if item:
                BSC_names.append(item.text())

        new_band_script = ["list", "of", "MML", "commands", "for", "new", "band"]
        new_site_script = ["list", "of", "MML", "commands", "for" , "new", "site"]
        tdd_mimo_script = ["list", "of", "MML", "commands", "for", "TDD", "MiMo"]

        if not site_codes:
            error_dialog = QMessageBox.critical(self, "Error", "Sites column cannot be empty", QMessageBox.Ok)

        else:

            if self.dropdown.currentText() == "New Band":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "NewBand_script_" + raw_time + ".txt")
                if file_path:
                    with open(file_path, 'w') as f:
                        f.writelines(f"{command}{site}}}\n" for command, site in product(new_band_script, site_names))


            if self.dropdown.currentText() == "New Site":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "NewSite_script_" + raw_time + ".txt")
                if file_path:
                    with open(file_path, 'w') as f:
                        f.writelines(f"{command}{site}}}\n" for command, site in product(new_site_script, site_names))
                        f.writelines(f'LST ADJNODE:LSTTYPE=BYNAME,NAME="{site}";{{{bsc}}} \n' for site, bsc in zip(site_codes, BSC_names))
                        f.writelines(f'LST ADJNODE:LSTTYPE=BYNAME,NAME="{site}";{{{rnc}}} \n' for site, rnc in zip(site_codes, RNC_names))

            if self.dropdown.currentText() == "TDD MiMo":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "TDD_MiMo_script_" + raw_time + ".txt")
                if file_path:
                    with open(file_path, 'w') as f:
                        f.writelines(f"{command}{site}}}\n" for command, site in product(tdd_mimo_script, site_names))

            if self.dropdown.currentText() == "DSP BRD":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "DSP_BRD_script_" + raw_time + ".txt")
                if file_path:
                    with open(file_path, 'w') as f:
                        f.writelines(
                            f"DSP BRD:;{{{site}}}\n" for site in site_names
                        )

            if self.dropdown.currentText() == "LST CELL":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "DSP_BRD_script_" + raw_time + ".txt")
                if file_path:
                    with open(file_path, 'w') as f:
                        f.writelines(
                            f"LST CELL:;{{{site}}}\n" for site in site_names
                        )

            if self.dropdown.currentText() == "UCELL Status":
                if not RNC_names:
                    error_dialog = QMessageBox.critical(self, "Error", "RNCs column cannot be empty", QMessageBox.Ok)

                else:
                    file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "UCELLCHK_script_" + raw_time + ".txt")
                    if file_path:
                        with open(file_path, 'w') as f:
                            for site, RNCs in zip(umts_names, RNC_names):
                                f.writelines(
                                    f"DSP UCELLCHK:CHECKSCOPE=NODEBNAME,NODEBNAME=\"{site}\";{{{RNCs}}}\n"
                                )

            if self.dropdown.currentText() == "Alarms Template":
                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "Alarms_Template" + raw_time + ".xlsx")
                if file_path:
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "ExportNE"
                    ws.append(["NE Name", "NE FDN"])

                    for site in site_names:
                        ws.append([f"{site}"])

                    wb.save(file_path)

            if self.dropdown.currentText() == "Boards Count":

                self.generate_button.setText('Please wait...')
                self.generate_button.setEnabled(False)
                QApplication.instance().processEvents()

                wb = Workbook()
                ws = wb.active
                ws.title = "Boards Count"
                ws.append(["NE Name", "Count"])

                for site in site_codes:
                    ws.append([f"{site}", self.get_boards_count(site)])

                file_path, _ = QFileDialog.getSaveFileName(self, 'Save as', "Boards_Count" + raw_time + ".xlsx")
                if file_path:
                    wb.save(file_path)

                self.generate_button.setEnabled(True)
                self.generate_button.setText('Generate')


    def replace_clicked(self):

        old_values = []
        for row in range(self.replacingTable.rowCount()):
            item = self.replacingTable.item(row, 0)
            if item:
                old_values.append(self.remove_white_spaces(item.text()))

        new_values = []
        for row in range(self.replacingTable.rowCount()):
            item = self.replacingTable.item(row, 1)
            if item:
                new_values.append(self.remove_white_spaces(item.text()))

        if not old_values:
            error_dialog = QMessageBox.critical(self, "Error","Old column cannot be empty", QMessageBox.Ok)


        else:

            self.replace_button_tab2.setText("Please wait...")
            self.replace_button_tab2.setEnabled(False)

            filepath,_ = QFileDialog.getOpenFileName(self,
                                                     "Choose a file",
                                                     QStandardPaths.writableLocation(QStandardPaths.DesktopLocation),
                                                     "Excel Files (*.xlsx *.xls)"
                                                     )

            if filepath:

                wb = xw.Book(filepath)
                numofchanges = 0
                for sheet in wb.sheets:
                    for old, new in zip(old_values, new_values):
                        data = sheet.used_range.value

                        if any(old in row for row in data):
                            sheet.used_range.api.Replace(
                                What=old,
                                Replacement=new,
                                LookAt=1,
                                MatchCase=False
                            )
                            numofchanges += 1

                app = xw.App(visible=False)
                wb.save()
                wb.close()
                app.quit()


                if numofchanges > 1:
                    QMessageBox.information(self,"Success", f"{numofchanges} sheets modified")

                if numofchanges == 0:
                    QMessageBox.information(self,"Done", "no changes made")

                if numofchanges == 1:
                    QMessageBox.information(self,"Success", "1 sheet modified")

            self.replace_button_tab2.setEnabled(True)
            self.replace_button_tab2.setText("Replace")


    def fill_clicked(self):

        self.fill_button_tab1.setText('Please wait...')
        self.fill_button_tab1.setEnabled(False)
        QApplication.instance().processEvents()

        csrf_request_headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:144.0) Gecko/20100101 Firefox/144.0',
            'Accept': 'application/json',
            'Accept-Language': 'en-US,en;q=0.5',
            'Referer': 'https://U2020_domainhttps://U2020_domain',
            'X-Requested-With': 'XMLHttpRequest',
            'Connection': 'keep-alive',
            'Sec-Fetch-Dest': 'empty',
            'Sec-Fetch-Mode': 'cors',
            'Sec-Fetch-Site': 'same-origin',
            'Priority': 'u=4',
        }
        csrf_token_request = self.logged_session.get('https://U2020_domain_session',
                                                headers=csrf_request_headers, verify=False)
        csrf_token = csrf_token_request.json()['csrfToken']

        site_names = []

        for row in range(self.generatingTable.rowCount()):
            item = self.generatingTable.item(row, 0)
            if item:
                site_names.append(item.text())

        if not site_names:
            error_dialog = QMessageBox.critical(self, "Error", "Sites column cannot be empty", QMessageBox.Ok)

        else:

            for item, row in zip(site_names, range(len(site_names))):

                request_headers = {
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:145.0) Gecko/20100101 Firefox/145.0',
                    'Accept': 'application/json, text/plain, */*',
                    'Accept-Language': 'en-US,en;q=0.5',
                    'Accept-Encoding': 'gzip, deflate, br, zstd',
                    'Content-Type': 'application/json',
                    'X-Requested-With': 'XMLHttpRequest',
                    'roarand': csrf_token,
                    'Origin': 'https://U2020_domainhttps://U2020_domain',
                    'Connection': 'keep-alive',
                    'Referer': 'https://U2020_domainhttps://U2020_domain',
                    'Sec-Fetch-Dest': 'empty',
                    'Sec-Fetch-Mode': 'cors',
                    'Sec-Fetch-Site': 'same-origin',
                }

                compt_json_data = {
                    'dataSourceCondition': '{"planId":0,"controller":false,"reportType":32,"primaryMoc":"PhySite","isDft":false}',
                    'multiInstanceCondition': '{"tableUuid":"a91562b4-9e0ad9c7-394a2dae-e7e69008-77a2132a"}',
                    'start': 0,
                    'sortInfo': {
                        'sortColumnName': 'omIp',
                        'sortType': 'ASC',
                    },
                    'viewSelected': False,
                    'hasLink': False,
                    'selectedExtraCols': [],
                    'linkedConditions': [],
                    'limit': 100,
                    'filterCondition': {
                        'filterInfo': [
                            {
                                'index': 1,
                                'type': 'multiColumnSearch',
                                'filterColumnName': 'neName',
                                'filterValue': [
                                    'CoMPT_' + item,
                                ],
                                'multiValueResultRule': 'or',
                                'singleValueMatchingRule': '0',
                            },
                            {
                                'index': 2,
                                'type': 'multiColumnSearch',
                                'filterColumnName': 'controllerName',
                                'filterValue': [
                                    'CoMPT_' + item,
                                ],
                                'multiValueResultRule': 'or',
                                'singleValueMatchingRule': '0',
                            },
                            {
                                'index': 3,
                                'type': 'multiColumnSearch',
                                'filterColumnName': 'neType',
                                'filterValue': [
                                    'CoMPT_' + item,
                                ],
                                'multiValueResultRule': 'or',
                                'singleValueMatchingRule': '0',
                            },
                            {
                                'index': 4,
                                'type': 'multiColumnSearch',
                                'filterColumnName': 'subnet',
                                'filterValue': [
                                    'CoMPT_' + item,
                                ],
                                'multiValueResultRule': 'or',
                                'singleValueMatchingRule': '0',
                            },
                            {
                                'index': 5,
                                'type': 'multiColumnSearch',
                                'filterColumnName': 'omIp',
                                'filterValue': [
                                    'CoMPT_' + item,
                                ],
                                'multiValueResultRule': 'or',
                                'singleValueMatchingRule': '0',
                            },
                        ],
                        'multiColumnResultRule': '[1] or [2] or [3] or [4] or [5]',
                        'fileId': '',
                        'columnMap': [
                            {
                                'title': 'State',
                                'key': 'state',
                            },
                            {
                                'title': 'NE Name',
                                'key': 'neName',
                            },
                            {
                                'title': 'Controller',
                                'key': 'controllerName',
                            },
                            {
                                'title': 'Type',
                                'key': 'neType',
                            },
                            {
                                'title': 'Subnet',
                                'key': 'subnet',
                            },
                            {
                                'title': 'OM IP',
                                'key': 'omIp',
                            },
                        ],
                        'filterType': 'COMMON',
                        'customSelectInfo': {},
                    },
                    'isRefresh': False,
                    'operationType': 'tableDataFind',
                    'refreshDeleteCondition': 1,
                    'delFileAfterUpload': True,
                }
                umts_rnc_json_data = {
                    'view': 'STATION',
                    'rat': 'UMTS',
                    'targetLine': 0,
                    'filterInfo': {
                        'keyWord': item,
                        'keyList': [
                            'name',
                            'idStr',
                            'homeNesStr',
                            'omIps',
                        ],
                    },
                    'isExpandAll': True,
                    'expandOrCloseKeys': [],
                }
                gsm_bsc_json_data = {
                    'view': 'STATION',
                    'rat': 'GSM',
                    'targetLine': 0,
                    'filterInfo': {
                        'keyWord': item,
                        'keyList': [
                            'name',
                            'idStr',
                            'homeNesStr',
                            'omIps',
                        ],
                    },
                    'isExpandAll': True,
                    'expandOrCloseKeys': [],
                }

                compt_name_response = self.logged_session.post(
                    'https://U2020_domain/...',
                    headers=request_headers, json=compt_json_data, verify=False)

                if compt_name_response.json()['dataList'] != []:

                    compt_name = compt_name_response.json()['dataList']
                    compt_name = [ast.literal_eval(item_in_str) for item_in_str in compt_name]
                    compt_name = compt_name[0]['neName']
                    self.generatingTable.setItem(row, 1, QTableWidgetItem(compt_name))


                else:
                    self.generatingTable.setItem(row, 1, QTableWidgetItem('not found'))

                umts_rnc_response = self.logged_session.post(
                    'https://U2020_domain/...',
                    headers=request_headers, json=umts_rnc_json_data, verify=False)

                if umts_rnc_response.json()['treeNodes'] != []:

                    umts_name = umts_rnc_response.json()['treeNodes'][-1]['displayInfo']['name']
                    rnc_name = umts_rnc_response.json()['treeNodes'][0]['displayInfo']['name'].split('(')[0]
                    self.generatingTable.setItem(row, 2, QTableWidgetItem(umts_name))
                    self.generatingTable.setItem(row, 3, QTableWidgetItem(rnc_name))


                else:
                    self.generatingTable.setItem(row, 2, QTableWidgetItem('not found'))
                    self.generatingTable.setItem(row, 3, QTableWidgetItem('not found'))

                gsm_bsc_response = self.logged_session.post(
                    'https://U2020_domain/...',
                    headers=request_headers, json=gsm_bsc_json_data, verify=False
                )

                if gsm_bsc_response.json()['treeNodes'] != []:
                    bsc_name = gsm_bsc_response.json()['treeNodes'][0]['displayInfo']['name']
                    self.generatingTable.setItem(row, 4, QTableWidgetItem(bsc_name))

                else:
                    self.generatingTable.setItem(row, 4, QTableWidgetItem('not found'))

            self.generatingTable.resizeColumnToContents(1)
            self.generatingTable.resizeColumnToContents(2)
            self.generatingTable.resizeColumnToContents(3)
            self.generatingTable.resizeColumnToContents(4)

        self.fill_button_tab1.setEnabled(True)
        self.fill_button_tab1.setText('Get sites info')


    def remove_white_spaces(self, string_to_clean):
        cleaned_string = re.sub(r'\s', '', string_to_clean)
        return cleaned_string


    def get_boards_count(self, site_to_find):

        csrf_request_headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:144.0) Gecko/20100101 Firefox/144.0',
            'Accept': 'application/json',
            'Accept-Language': 'en-US,en;q=0.5',
            'Referer': 'U2020_domain',
            'X-Requested-With': 'XMLHttpRequest',
            'Connection': 'keep-alive',
            'Sec-Fetch-Dest': 'empty',
            'Sec-Fetch-Mode': 'cors',
            'Sec-Fetch-Site': 'same-origin',
            'Priority': 'u=4',
        }
        csrf_token_request = self.logged_session.get('U2020_domain/...',
                                                headers=csrf_request_headers, verify=False)
        csrf_token = csrf_token_request.json()['csrfToken']

        request_headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:145.0) Gecko/20100101 Firefox/145.0',
            'Accept': 'application/json, text/plain, */*',
            'Accept-Language': 'en-US,en;q=0.5',
            'Accept-Encoding': 'gzip, deflate, br, zstd',
            'Content-Type': 'application/json',
            'X-Requested-With': 'XMLHttpRequest',
            'roarand': csrf_token,
            'Origin': 'https://U2020_domain/...',
            'Connection': 'keep-alive',
            'Referer': 'https://U2020_domain/...',
            'Sec-Fetch-Dest': 'empty',
            'Sec-Fetch-Mode': 'cors',
            'Sec-Fetch-Site': 'same-origin',
        }

        json_data = {
            'view': 'STATION',
            'rat': 'LTE',
            'targetLine': 0,
            'filterInfo': {
                'keyWord': site_to_find,
                'keyList': [
                    'name',
                    'idStr',
                    'omIps',
                ],
            },
            'isExpandAll': True,
            'expandOrCloseKeys': [],
        }

        response = self.logged_session.post(
            'https://U2020_domain/...',
            headers=request_headers,
            json=json_data,
            verify=False
        )

        neUId = response.json()['treeNodes'][-2]['displayInfo']['nodeId']

        bbp_json_data = {
            'planId': 0,
            'neUid': neUId,
            'mocName': 'BBP',
            'start': 0,
            'limit': 10000,
            'isListMoc': False,
            'listMocInfo': None,
        }

        rru_json_data = {
            'planId': 0,
            'neUid': neUId,
            'mocName': 'RRU',
            'start': 0,
            'limit': 10000,
            'isListMoc': False,
            'listMocInfo': None,
        }

        bbp_response = self.logged_session.post(
            'https://U2020_domain/...',
            headers=request_headers,
            json=bbp_json_data,
            verify=False
        )

        rru_response = self.logged_session.post(
            'https://U2020_domain/...',
            headers=request_headers,
            json=rru_json_data,
            verify=False
        )

        raw_brds = bbp_response.json()['tableData']
        brds_list = [item['tableRecordData'][11]['dispName'] for item in raw_brds]

        brds_count_list = Counter(brds_list)
        brds_count = ""
        for item in brds_count_list:
            brds_count += str(brds_count_list[item]) + "*" + item + " + "

        raw_rrus = rru_response.json()['tableData']
        rrus_list = [item['tableRecordData'][21]['dispName'] for item in raw_rrus]

        rrus_count_list = Counter(rrus_list)
        rrus_count = ""
        for item in rrus_count_list:
            rrus_count += str(rrus_count_list[item]) + "*" + item + " + "

        total_count = brds_count + rrus_count
        total_count = total_count[0:-2]

        return total_count


















































