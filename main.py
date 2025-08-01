import xml.etree.ElementTree as ET
import pandas as pd
from collections import defaultdict


class ExcelReader:
    def __init__(self, file_path: str, skip_rows: int = 3):
        self.file_path = file_path
        self.dataframe = None
        self.skip_rows = skip_rows

    def read_excel(self):
        try:
            self.dataframe = pd.read_excel(self.file_path, skiprows=self.skip_rows)
        except Exception as e:
            raise ValueError(f"Ошибка при чтении файла: {str(e)}")

    def processing_dataframe(self):
        df = self.dataframe
        df = df.drop(columns=['№ п/п'])
        df['ФИО'] = df['ФИО'].str.upper()
        df[['Фамилия', 'Имя', 'Отчество']] = df['ФИО'].str.split(n=2, expand=True)
        df = df.drop(columns=['ФИО'])
        df = df[['№лицевого счета', 'Фамилия', 'Имя', 'Отчество', 'Адрес']]
        df = df.rename(columns={'№лицевого счета': 'ЛС'})
        df = df.dropna()
        df['ЛС'] = (df['ЛС'].astype(int)).astype(str)
        self.dataframe = df

    def get_data(self):
        return self.dataframe


class BaseXMLParser:
    shared_records = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))

    def __init__(self, file_path: str):
        self.file_path = file_path
        self.tree = ET.parse(file_path)
        self.root = self.tree.getroot()

    def get_elements(self, header: str):
        return self.root.iter(header)

    @classmethod
    def add_data_to_shared(cls, fn, sn, tn, data):
        cls.shared_records[fn][sn][tn].append(data)

    def process_file(self, identity_header: str, first_name: str, second_name: str, third_name: str, bio: list) -> dict:
        individuals_headers = self.get_elements(identity_header)

        for individual in individuals_headers:
            fn = self.get_element(first_name, individual)
            sn = self.get_element(second_name, individual)
            tn = self.get_element(third_name, individual)

            elements_found = False

            for inf in bio:
                element = self.get_element(inf, individual)
                if element:
                    self.add_data_to_shared(fn, sn, tn, element)
                    elements_found = True

            if not elements_found:
                self.add_data_to_shared(fn, sn, tn, '')

    @staticmethod
    def get_element(element: str, individual) -> str:
        el = individual.find(element)
        if el is not None and el.text:
            return el.text.upper()


class XMLProcessor:
    def __init__(self):
        self.parsers = []

    def load_file(self, file_path: str, identity_header: str, first_name: str, second_name: str, third_name: str, bio: list):
        parser = BaseXMLParser(file_path)
        self.parsers.append(parser)
        parser.process_file(identity_header, first_name, second_name, third_name, bio)

    @staticmethod
    def get_shared_records():
        return BaseXMLParser.shared_records


if __name__ == '__main__':
    processor_xml = XMLProcessor()
    processor_xml.load_file(
        'file1.xml',
        'header',
        'FIRST_NAME',
        'SECOND_NAME',
        'THIRD_NAME',
        [
            'YEAR',
            'CITY',
            'VALUE',
         ]
    )

    processor_xml.load_file(
        'file2.xml',
        'header',
        'Фамилия',
        'Имя',
        'Отчество',
        [
            'Дата',
            'Место',
        ]
    )

    processor_xml.load_file(
        'header.xml',
        'ФЛ',
        'Фамилия',
        'Имя',
        'Отчество',
        [
            'Дата',
            'Место',
            'Гражданство'
        ]
    )

    records = processor_xml.get_shared_records()

    reader = ExcelReader('Base>.xlsx')
    reader.read_excel()
    reader.processing_dataframe()
    payers_df = reader.get_data()
    fio_payers = {}
    ls_payers = {}
    for index, row in payers_df.iterrows():
        ls = row['ЛС']
        last_name = row['Фамилия']
        first_name = row['Имя']
        patronymic = row['Отчество']

        if last_name not in fio_payers:
            fio_payers[last_name] = {}
        if first_name not in fio_payers[last_name]:
            fio_payers[last_name][first_name] = {}
        if patronymic not in fio_payers[last_name][first_name]:
            fio_payers[last_name][first_name][patronymic] = set()

        fio_payers[last_name][first_name][patronymic].add(ls)
        ls_payers[row['ЛС']] = row['Адрес']

    count_fio = 0
    count_ls = 0

    result_data = {}
    result_txt = []

    for fn, values_after_fn in records.items():
        if fn in fio_payers:
            for sn, values_after_sn in values_after_fn.items():
                if sn in fio_payers[fn]:
                    for tn, bio in values_after_sn.items():
                        if tn in fio_payers[fn][sn]:
                            result_txt.append(f'{fn} {sn} {tn} {bio}\n')
                            lss = fio_payers[fn][sn][tn]
                            count_fio += 1
                            for ls in lss:
                                result_txt.append(f'{ls} {ls_payers[ls]}\n')
                                if 'Фамилия' not in result_data:
                                    result_data['Фамилия'] = [fn]
                                    result_data['Имя'] = [sn]
                                    result_data['Отчество'] = [tn]
                                    result_data['ЛС'] = [ls]
                                    result_data['Адрес'] = [ls_payers[ls]]
                                    result_data['Данные из реестра'] = [bio]
                                else:
                                    result_data['Фамилия'].append(fn)
                                    result_data['Имя'].append(sn)
                                    result_data['Отчество'].append(tn)
                                    result_data['ЛС'].append(ls)
                                    result_data['Адрес'].append(ls_payers[ls])
                                    result_data['Данные из реестров'].append(bio)
                                count_ls += 1

                            result_txt.append(f'{'-' * 40}\n')

    meta_result = ['Отчет\n',
                   f'Количество совпадений ФИО: {count_fio}\n',
                   f'Количество ЛС: {count_ls}\n',
                   f'{'-' * 40}\n']

    with open('report.txt', 'w', encoding='utf-8') as file:
        file.writelines(meta_result)
        file.writelines(result_txt)

    result_df = pd.DataFrame(result_data)
    result_df.to_excel('output.xlsx')

    with pd.ExcelWriter('Совпадения_ФИО.xlsx') as writer:
        pd.DataFrame({
            'Описание': ['Отчет', '',
                         f'Количество совпадений ФИО: {count_fio}',
                         f'Количество ЛС: {count_ls}']
        }).to_excel(writer, sheet_name='Лист1', index=False, startrow=0)

        result_df.to_excel(writer, sheet_name='Лист1', startrow=5, index=False)
