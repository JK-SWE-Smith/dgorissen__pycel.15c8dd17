# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

"""
    ExcelOpxWrapper : Can be run anywhere but only with post 2010 Excel formats
    ExcelOpxWrapperNoData  :
        Can be initialized with a instance of an OpenPyXl workbook
"""

import abc
import collections
import os
from unittest import mock

from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.formula.translate import Translator

from pycel.excelutil import AddressCell, AddressRange, flatten, is_address

ARRAY_FORMULA_NAME = '=CSE_INDEX'
ARRAY_FORMULA_FORMAT = '{}(%s,%s,%s,%s,%s)'.format(ARRAY_FORMULA_NAME)


class ExcelWrapper:
    __metaclass__ = abc.ABCMeta

    RangeData = collections.namedtuple('RangeData', 'address formula values')

    @abc.abstractmethod
    def get_range(self, address):
        """"""

    @abc.abstractmethod
    def get_used_range(self):
        """"""

    @abc.abstractmethod
    def get_active_sheet_name(self):
        """"""

    def get_formula_from_range(self, address):
        if not is_address(address):
            address = AddressRange(address)
        result = self.get_range(address)
        if isinstance(address, AddressCell):
            return result.formula if result.formula.startswith("=") else None
        else:
            return tuple(tuple(
                self.get_formula_from_range(a) for a in row
            ) for row in result.resolve_range)

    def get_formula_or_value(self, address):
        if not is_address(address):
            address = AddressRange(address)
        result = self.get_range(address)
        if isinstance(address, AddressCell):
            return result.formula or result.values
        else:
            return tuple(tuple(
                self.get_formula_or_value(a) for a in row
            ) for row in result.resolve_range)


class _OpxRange(ExcelWrapper.RangeData):
    """ Excel range wrapper that distributes reduced api used by compiler
        (Formula & Value)
    """
    def __new__(cls, cells, cells_dataonly, address):
        formula = None
        value = cells[0][0].value
        if isinstance(value, str) and value.startswith(ARRAY_FORMULA_NAME):
            # if this range refers to a CSE Array Formula, get the formula
            front, *args = cells[0][0].value[:-1].rsplit(',', 4)

            # if this range corresponds to the top left of a CSE Array formula
            if (args[0] == args[1] == '1') and all(
                    c.value and c.value.startswith(front)
                    for c in flatten(cells)):
                # apply formula to the range
                formula = '={%s}' % front[len(ARRAY_FORMULA_NAME) + 1:]
        else:
            formula = tuple(tuple(cls.cell_to_formula(cell) for cell in row)
                            for row in cells)

        values = tuple(tuple(cell.value for cell in row)
                       for row in cells_dataonly)
        return ExcelWrapper.RangeData.__new__(cls, address, formula, values)

    @classmethod
    def cell_to_formula(cls, cell):
        if cell.value is None:
            return ''
        else:
            formula = str(cell.value)
            if not formula.startswith('='):
                return ''

            elif formula.startswith('={') and formula[-1] == '}':
                # This is not in a CSE Array Context
                return f'=index({formula[1:]},1,1)'

            elif formula.startswith(ARRAY_FORMULA_NAME):
                # These are CSE Array formulas as encoded from sheet
                params = formula[len(ARRAY_FORMULA_NAME) + 1:-1].rsplit(',', 4)
                start_row = cell.row - int(params[1]) + 1
                start_col_idx = cell.col_idx - int(params[2]) + 1
                end_row = start_row + int(params[3]) - 1
                end_col_idx = start_col_idx + int(params[4]) - 1
                cse_range = AddressRange(
                    (start_col_idx, start_row, end_col_idx, end_row),
                    sheet=cell.parent.title)
                return f'=index({cse_range.quoted_address},{params[1]},{params[2]})'
            else:
                return formula

    @property
    def resolve_range(self):
        return AddressRange(
            (self.address.start.col_idx,
             self.address.start.row,
             self.address.start.col_idx + len(self.values[0]) - 1,
             self.address.start.row + len(self.values) - 1),
            sheet=self.address.sheet
        ).resolve_range


class _OpxCell(_OpxRange):
    """ Excel cell wrapper that distributes reduced api used by compiler
        (Formula & Value)
    """
    def __new__(cls, cell, cell_dataonly, address):
        assert isinstance(address, AddressCell)
        return ExcelWrapper.RangeData.__new__(
            cls, address, cls.cell_to_formula(cell), cell_dataonly.value)


class ExcelOpxWrapper(ExcelWrapper):
    """ OpenPyXl implementation for ExcelWrapper interface """
    CfRule = collections.namedtuple('CfRule',
        'formula priority dxf_id dxf stop_if_true')

    def __init__(self, filename, app=None):
        self.filename = filename
        self.app = app
        self.workbook = None
        self.workbook_dataonly = None
        self._sheet = None
        self.load()

    def max_col_row(self, sheet):
        """ Return the max column and row used in a sheet """
        return sheet.max_column, sheet.max_row

    @property
    def defined_names(self):
        return self.workbook.defined_names

    def table(self, table_name):
        """ Return the table and the sheet it was found on

        :param table_name: name of table to retrieve
        :return: table, sheet_name
        """
        for sheet_name in self.workbook.sheetnames:
            ws = self.workbook[sheet_name]
            tables = self._worksheet_tables(ws)
            for table in tables:
                if table.name == table_name:
                    return table, sheet_name
        return None, None

    def table_name_containing(self, address):
        """ Return the table name containing the address given """
        if not is_address(address):
            address = AddressRange(address)
        sheet = address.sheet if hasattr(address, 'sheet') else self.get_active_sheet_name()
        ws = self.workbook[sheet]
        tables = self._worksheet_tables(ws)
        for table in tables:
            table_range = AddressRange(table.ref, sheet=sheet)
            if address in table_range:
                return table.name
        return None

    def _worksheet_tables(self, ws):
        """::HACK:: workaround for unsupported tables access in openpyxl < 3.0.4"""
        try:
            return ws.tables.values()
        except AttributeError:
            return []

    def conditional_format(self, address):
        """ Return the conditional formats applicable for this cell """
        if not is_address(address):
            address = AddressRange(address)
        sheet = address.sheet if hasattr(address, 'sheet') else self.get_active_sheet_name()
        ws = self.workbook[sheet]
        cell_address = address.address if hasattr(address, 'address') else address
        cf_rules = []
        for cf, rules in ws.conditional_formatting._cf_rules.items():
            if cell_address in cf:
                for rule in rules:
                    cf_rules.append(self.CfRule(
                        formula=rule.formula,
                        priority=rule.priority,
                        dxf_id=rule.dxf_id,
                        dxf=rule.dxf,
                        stop_if_true=rule.stopIfTrue
                    ))
        return cf_rules

    def load(self):
        self.workbook = load_workbook(filename=self.filename)
        self.workbook_dataonly = load_workbook(filename=self.filename, data_only=True)

    def load_array_formulas(self):
        self.old_load_array_formulas()

    def old_load_array_formulas(self):
        """expand array formulas"""
        pass

    def set_sheet(self, s):
        if isinstance(s, str):
            self._sheet = self.workbook[s]
        elif isinstance(s, int):
            self._sheet = self.workbook.worksheets[s]
        else:
            self._sheet = s

    @staticmethod
    def from_excel(value, *args, **kwargs):
        return value

    def get_range(self, address):
        if not is_address(address):
            address = AddressRange(address)
        sheet = address.sheet if hasattr(address, 'sheet') else self.get_active_sheet_name()
        ws = self.workbook[sheet]
        ws_data = self.workbook_dataonly[sheet]
        if isinstance(address, AddressCell):
            cell = ws[address.address]
            cell_data = ws_data[address.address]
            return _OpxCell(cell, cell_data, address)
        else:
            cells = tuple(tuple(ws[row][col] for col in range(
                address.start.col_idx, address.end.col_idx + 1))
                for row in range(address.start.row, address.end.row + 1))
            cells_dataonly = tuple(tuple(ws_data[row][col] for col in range(
                address.start.col_idx, address.end.col_idx + 1))
                for row in range(address.start.row, address.end.row + 1))
            return _OpxRange(cells, cells_dataonly, address)

    def get_used_range(self):
        sheet = self._sheet or self.workbook.active
        return AddressRange(
            (1, 1, sheet.max_column, sheet.max_row),
            sheet=sheet.title)

    def get_active_sheet_name(self):
        return (self._sheet or self.workbook.active).title


class ExcelOpxWrapperNoData(ExcelOpxWrapper):
    """ ExcelWrapper interface from openpyxl workbook,
        without data_only workbook """

    @staticmethod
    def excel_value(formula, value):
        """A openpyxl sheet does not have values for formula cells"""
        return None if formula else value

    class OpxRange(_OpxRange):
        def __new__(cls, range_data):
            values = tuple(
                tuple(ExcelOpxWrapperNoData.excel_value(*cell)
                      for cell in zip(row_f, row_v))
                for row_f, row_v in zip(range_data.formula, range_data.values)
            )
            return ExcelWrapper.RangeData.__new__(
                cls, range_data.address, range_data.formula, values)

    class OpxCell(_OpxCell):
        def __new__(cls, cell_data):
            value = ExcelOpxWrapperNoData.excel_value(
                cell_data.formula, cell_data.values)
            return ExcelWrapper.RangeData.__new__(
                cls, cell_data.address, cell_data.formula, value)

    def __init__(self, workbook, filename='Unknown'):
        super().__init__(filename=filename)
        assert isinstance(workbook, Workbook)
        self.workbook = workbook
        self.workbook_dataonly = workbook
        self.load_array_formulas()

    def get_range(self, address):
        data = super().get_range(address)
        if isinstance(data.values, tuple):
            return self.OpxRange(data)
        else:
            return self.OpxCell(data)
