# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import collections
import hashlib
import itertools as it
import json
import logging
import math
import os
import pickle
from numbers import Number

import networkx as nx
import numpy as np
from ruamel.yaml import YAML

from pycel.excelformula import ExcelFormula
from pycel.excelutil import (
    AddressCell,
    AddressRange,
    ERROR_CODES,
    flatten,
    is_address,
    iterative_eval_tracker,
    list_like,
)
from pycel.excelwrapper import ExcelOpxWrapper, ExcelOpxWrapperNoData

REF_START = '=_REF_("'
REF_END = '")'
REF_FORMAT = REF_START + '{}' + REF_END

Mismatch = collections.namedtuple('Mismatch', 'original calced formula')

pycel_logger = logging.getLogger('pycel')


class ExcelCompiler:
    """Class responsible for taking an Excel spreadsheet and compiling it
    to an instance that can be serialized to disk, and executed
    independently of excel.
    """
    save_file_extensions = 'pkl', 'pickle', 'yml', 'yaml', 'json'

    def __init__(self, filename=None, excel=None, plugins=None, cycles=None):
        """ Build a compiler instance to organize the formula for a workbook

        :param filename: Excel filename to load from (xlsx or `to_file`)
        :param excel: Opened instance of ExcelWrapper or openpyxl workbook
        :param plugins: module paths for plugin lib functions
        :param cycles: Override workbook iterative calculation settings
        """
        self._filename = filename
        self._excel = None
        self._file_hash = None
        self._graph = None
        self._cells = {}
        self._cycles = cycles
        self._plugins = plugins
        self._extra_data = {}
        self._evaluation_graph = None
        self.conditional_formats = {}
        
        if excel is not None:
            self._excel = excel
        elif filename is not None:
            # Load the Excel file
            if filename.endswith('.xlsx') or filename.endswith('.xls'):
                self._excel = self._load_excel(filename)
                self._file_hash = self._compute_file_md5_digest(filename)
            else:
                # Try to load from a serialized file
                pass

    def _load_excel(self, filename):
        """Load an Excel file and return a wrapper"""
        # This would use ExcelOpxWrapper or similar
        # For now, we'll create a basic wrapper
        from pycel.excelwrapper import ExcelOpxWrapper
        return ExcelOpxWrapper(filename)

    def __getstate__(self):
        """TODO: Implement this function"""
        state = {
            '_filename': self._filename,
            '_file_hash': self._file_hash,
            '_cells': self._cells,
            '_cycles': self._cycles,
            '_extra_data': self._extra_data,
            'conditional_formats': self.conditional_formats,
        }
        return state

    def __setstate__(self, d):
        """TODO: Implement this function"""
        self._filename = d.get('_filename')
        self._file_hash = d.get('_file_hash')
        self._cells = d.get('_cells', {})
        self._cycles = d.get('_cycles')
        self._extra_data = d.get('_extra_data', {})
        self.conditional_formats = d.get('conditional_formats', {})
        self._excel = None
        self._graph = None
        self._evaluation_graph = None

    @staticmethod
    def _compute_file_md5_digest(filename):
        """TODO: Implement this function"""
        hash_md5 = hashlib.md5()
        with open(filename, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()

    @property
    def _compute_excel_file_md5_digest(self):
        """TODO: Implement this function"""
        if self._filename and os.path.exists(self._filename):
            return self._compute_file_md5_digest(self._filename)
        return None

    @property
    def hash_matches(self):
        """TODO: Implement this function"""
        if self._file_hash is None or self._filename is None:
            return False
        return self._file_hash == self._compute_excel_file_md5_digest

    @property
    def eval(self):
        """TODO: Implement this function"""
        return self._evaluate

    @classmethod
    def _filename_has_extension(cls, filename):
        """TODO: Implement this function"""
        if filename is None:
            return False
        return any(filename.endswith('.' + ext) for ext in cls.save_file_extensions)

    def _to_text(self, filename=None, is_json=False):
        """Serialize to a json/yaml file"""
        """TODO: Implement this function"""
        if filename is None:
            if self._filename:
                base = self._filename.rsplit('.', 1)[0]
                ext = 'json' if is_json else 'yml'
                filename = f"{base}.{ext}"
            else:
                raise ValueError("No filename provided")

        state = self.__getstate__()
        
        # Add metadata
        state['_pycel_version'] = '1.0'
        state['_filename'] = self._filename
        
        if is_json:
            with open(filename, 'w') as f:
                json.dump(state, f, indent=2, default=str)
        else:
            yaml = YAML()
            with open(filename, 'w') as f:
                yaml.dump(state, f)

    @classmethod
    def _from_text(cls, filename, is_json=False):
        """deserialize from a json/yaml file"""
        """TODO: Implement this function"""
        if is_json:
            with open(filename, 'r') as f:
                data = json.load(f)
        else:
            yaml = YAML()
            with open(filename, 'r') as f:
                data = yaml.load(f)
        
        compiler = cls()
        compiler.__setstate__(data)
        return compiler

    def to_file(self, filename=None, file_types=('pkl', 'yml')):
        """ Save the spreadsheet to a file so it can be loaded later w/o excel

        :param filename: filename to save as, defaults to xlsx_name + file_type
        :param file_types: one or more of: pkl, pickle, yml, yaml, json

        If the filename has one of the expected extensions, then this
        parameter is ignored.

        The text file formats (yaml and json) provide the benefits of:
            1. Can `diff` subsequent version of xlsx to monitor changes.
            2. Can "debug" the generated code.
                Since the compiled code is marked with the line number in
                the text file and will be shown by debuggers and stack traces.
            3. The file size on disk is somewhat smaller than pickle files

        The pickle file format provides the benefits of:
            1. Much faster to load (5x to 10x)
            2. ...  (no #2, speed is the thing)
        """
        """TODO: Implement this function"""
        if filename is None and self._filename:
            base = self._filename.rsplit('.', 1)[0]
            filename = base
        elif filename is None:
            raise ValueError("No filename provided")

        # Determine file type from extension if present
        if self._filename_has_extension(filename):
            ext = filename.rsplit('.', 1)[1]
            if ext in ('pkl', 'pickle'):
                file_types = ('pkl',)
            elif ext in ('yml', 'yaml'):
                file_types = ('yml',)
            elif ext == 'json':
                file_types = ('json',)

        for file_type in file_types:
            if file_type in ('pkl', 'pickle'):
                full_filename = f"{filename}.pkl" if not filename.endswith('.pkl') else filename
                with open(full_filename, 'wb') as f:
                    pickle.dump(self.__getstate__, f)
            elif file_type in ('yml', 'yaml'):
                full_filename = f"{filename}.yml" if not filename.endswith('.yml') else filename
                self._to_text(full_filename, is_json=False)
            elif file_type == 'json':
                full_filename = f"{filename}.json" if not filename.endswith('.json') else filename
                self._to_text(full_filename, is_json=True)

    @classmethod
    def from_file(cls, filename, plugins=None):
        """ Load the spreadsheet saved by `to_file`

        :param filename: filename to load from, can be xlsx_name
        :param plugins: module paths for plugin lib functions
        """
        """TODO: Implement this function"""
        if filename.endswith('.pkl') or filename.endswith('.pickle'):
            with open(filename, 'rb') as f:
                data = pickle.load(f)
            compiler = cls()
            compiler.__setstate__(data)
            compiler._plugins = plugins
            return compiler
        elif filename.endswith('.yml') or filename.endswith('.yaml'):
            return cls._from_text(filename, is_json=False)
        elif filename.endswith('.json'):
            return cls._from_text(filename, is_json=True)
        else:
            # Try to find the file with various extensions
            for ext in cls.save_file_extensions:
                try_file = f"{filename}.{ext}"
                if os.path.exists(try_file):
                    return cls.from_file(try_file, plugins)
            raise ValueError(f"Could not find file: {filename}")

    def export_to_dot(self, filename=None):
        """TODO: Implement this function"""
        if self._graph is None:
            self._gen_graph(None)
        
        if filename is None:
            filename = self._filename.rsplit('.', 1)[0] + '.dot'
        
        nx.drawing.nx_pydot.write_dot(self._graph, filename)
        return filename

    def export_to_gexf(self, filename=None):
        """TODO: Implement this function"""
        if self._graph is None:
            self._gen_graph(None)
        
        if filename is None:
            filename = self._filename.rsplit('.', 1)[0] + '.gexf'
        
        nx.write_gexf(self._graph, filename)
        return filename

    def plot_graph(self, layout_type='spring_layout'):
        """TODO: Implement this function"""
        if self._graph is None:
            self._gen_graph(None)
        
        import matplotlib.pyplot as plt
        
        layout_func = getattr(nx, layout_type)
        pos = layout_func(self._graph)
        
        nx.draw(self._graph, pos, with_labels=True, node_color='lightblue',
                font_size=8, font_weight='bold')
        plt.show()

    def set_value(self, address, value, set_as_range=False):
        """ Set the value of one or more cells or ranges

        :param address: `str`, `AddressRange`, `AddressCell` or a tuple, list
            or an iterable of these three
        :param value: value to set.  This can be a value or a tuple/list
            which matches the shapes needed for the given address/addresses
        :param set_as_range: With a single range address and a list like value,
            set to true to set the entire range to the inserted list.
        """
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressCell(address)
        
        if isinstance(address, AddressRange):
            if set_as_range and list_like(value):
                # Set entire range to the list value
                for cell_addr in address:
                    self.set_value(cell_addr, value)
            else:
                # Set each cell in the range
                addresses = list(address)
                if list_like(value) and not isinstance(value, (str, tuple)):
                    flat_value = flatten(value)
                    for addr, val in zip(addresses, flat_value):
                        self.set_value(addr, val)
                else:
                    for addr in addresses:
                        self.set_value(addr, value)
        else:
            # Single cell address
            cell = self._cells.get(str(address))
            if cell is None:
                cell = _Cell(address, value=value, excel=self._excel)
                self._cells[str(address)] = cell
            else:
                cell.value = value
                self._reset(cell)

    def _reset(self, cell):
        """TODO: Implement this function"""
        if cell.formula:
            cell.value = None
        # Reset dependent cells
        if self._graph:
            for dependent in self._graph.successors(cell):
                self._reset(dependent)

    def value_tree_str(self, address, indent=0):
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressCell(address)
        
        lines = []
        for line in self._value_tree_str(address, indent):
            lines.append(line)
        return '\n'.join(lines)

    def _value_tree_str(self, address, indent=0):
        """Generator which returns a formatted dependency graph"""
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressCell(address)
        
        cell = self._cells.get(str(address))
        if cell is None:
            yield " " * indent + f"{address} = (not found)"
            return
        
        yield " " * indent + f"{address} = {cell.value}"
        
        if cell.formula:
            yield " " * indent + f"  Formula: {cell.formula}"
            
        if self._graph:
            for predecessor in self._graph.predecessors(cell):
                yield from self._value_tree_str(predecessor.address, indent + 2)

    def recalculate(self):
        """Recalculate all of the known cells"""
        """TODO: Implement this function"""
        for cell in self._cells.values():
            if cell.formula:
                cell.value = None
        
        # Evaluate all cells with formulas
        for cell in self._cells.values():
            if cell.formula and cell.needs_calc:
                self._evaluate(cell.address)

    def trim_graph(self, input_addrs, output_addrs):
        """Remove unneeded cells from the graph"""
        """TODO: Implement this function"""
        if self._graph is None:
            self._gen_graph(None)
        
        # Convert addresses to cells
        input_cells = set()
        for addr in input_addrs:
            if isinstance(addr, str):
                addr = AddressCell(addr)
            cell = self._cells.get(str(addr))
            if cell:
                input_cells.add(cell)
        
        output_cells = set()
        for addr in output_addrs:
            if isinstance(addr, str):
                addr = AddressCell(addr)
            cell = self._cells.get(str(addr))
            if cell:
                output_cells.add(cell)
        
        # Find all nodes that are needed
        needed_cells = set()
        for cell in output_cells:
            if cell in self._graph:
                needed_cells.add(cell)
                for predecessor in nx.ancestors(self._graph, cell):
                    needed_cells.add(predecessor)
        
        # Remove cells that are not needed
        cells_to_remove = set(self._graph.nodes()) - needed_cells
        self._graph.remove_nodes_from(cells_to_remove)
        
        # Also remove from _cells
        for cell in cells_to_remove:
            del self._cells[str(cell.address)]

    def validate_serialized(self, **kwargs):
        """TODO: Implement this function"""
        # Basic validation - check that we have cells
        if not self._cells:
            return False
        
        # Check that all cells can be serialized and deserialized
        try:
            state = self.__getstate__()
            test_compiler = self.__class__()
            test_compiler.__setstate__(state)
            return True
        except Exception as e:
            pycel_logger.error(f"Validation failed: {e}")
            return False

    def validate_calcs(self, output_addrs=None, sheet=None, verify_tree=
        True, tolerance=None, raise_exceptions=False):
        """For each address, calc the value, and verify that it matches

        This is a debugging tool which will show which cells evaluate
        differently than they do for excel.

        :param output_addrs: The cells to evaluate from (defaults to all)
        :param sheet: The sheet to evaluate from (defaults to all)
        :param verify_tree: Follow the tree to any precedent nodes
        :return: dict of addresses with good/bad values that failed to verify
        """
        """TODO: Implement this function"""
        results = {'good': [], 'bad': [], 'errors': []}
        
        # Get cells to validate
        cells_to_validate = []
        if output_addrs:
            for addr in output_addrs:
                if isinstance(addr, str):
                    addr = AddressCell(addr)
                cell = self._cells.get(str(addr))
                if cell:
                    cells_to_validate.append(cell)
        else:
            cells_to_validate = list(self._cells.values())
        
        # Filter by sheet if specified
        if sheet:
            cells_to_validate = [c for c in cells_to_validate 
                                 if c.address.sheet == sheet]
        
        for cell in cells_to_validate:
            try:
                # Get the value from Excel
                if self._excel:
                    excel_value = self._excel.get_value(cell.address)
                else:
                    excel_value = None
                
                # Calculate our value
                our_value = self._evaluate(cell.address)
                
                # Compare
                if cell.close_enough(excel_value, tol=tolerance):
                    results['good'].append(str(cell.address))
                else:
                    results['bad'].append(Mismatch(
                        original=excel_value,
                        calced=our_value,
                        formula=cell.formula.python_code if cell.formula else None
                    ))
            except Exception as e:
                if raise_exceptions:
                    raise
                results['errors'].append((str(cell.address), str(e)))
        
        return results

    def formula_cells(self, sheet=None):
        """Iterate all cells and find cells with formulas"""
        """TODO: Implement this function"""
        for cell in self._cells.values():
            if cell.formula:
                if sheet is None or cell.address.sheet == sheet:
                    yield cell

    def _make_cells(self, address):
        """Given an AddressRange or AddressCell generate compiler Cells"""
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressCell(address)
        
        if address.is_range:
            # Get data from Excel
            if self._excel:
                data = self._excel.get_range(address)
                if data.formula:
                    # It's a range formula
                    cell = _CellRange(data, excel=self._excel)
                    self._cells[str(address)] = cell
                    return cell
                else:
                    # Create cells for each address in the range
                    for addr in address:
                        self._make_cells(addr)
        else:
            # Single cell
            if self._excel:
                data = self._excel.get_range(address)
                if data.formula:
                    cell = _Cell(address, value=data.value, 
                                formula=data.formula, excel=self._excel)
                else:
                    cell = _Cell(address, value=data.value, excel=self._excel)
                self._cells[str(address)] = cell
                return cell
        
        return None

    def _evaluate_range(self, address):
        """Evaluate a range"""
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressRange(address)
        
        if not address.is_range:
            return self._evaluate(address)
        
        # Get all cells in the range
        values = []
        for addr in address:
            val = self._evaluate(addr)
            values.append(val)
        
        # Reshape to match the range dimensions
        rows = address.size[0]
        cols = address.size[1] if len(address.size) > 1 else 1
        
        if cols == 1:
            return values
        else:
            return [values[i*cols:(i+1)*cols] for i in range(rows)]

    def _evaluate(self, address):
        """Evaluate a single cell"""
        """TODO: Implement this function"""
        if isinstance(address, str):
            address = AddressCell(address)
        
        cell = self._cells.get(str(address))
        if cell is None:
            # Try to get from Excel
            if self._excel:
                data = self._excel.get_range(address)
                if data.value is not None:
                    return data.value
            return None
        
        if cell.value is not None:
            return cell.value
        
        if cell.formula:
            # Evaluate the formula
            try:
                result = cell.formula.evaluate()
                cell.value = result
                return result
            except Exception as e:
                pycel_logger.error(f"Error evaluating {address}: {e}")
                raise
        
        return cell.value

    def _evaluate_non_iterative(self, address):
        """ evaluate a cell or cells in the spreadsheet

        :param address: str, AddressRange, AddressCell or a tuple or list
            or iterable of these three
        :return: evaluated value/values
        """
        """TODO: Implement this function"""
        if isinstance(address, (tuple, list)):
            return [self._evaluate_non_iterative(addr) for addr in address]
        
        if isinstance(address, AddressRange):
            return self._evaluate_range(address)
        
        return self._evaluate(address)

    def _evaluate_iterative(self, address, iterations=None, tolerance=None):
        """ evaluate a cell or cells in a spreadsheet with cycles

        reference: https://support.microsoft.com/en-us/office/
                    8540bd0f-6e97-4483-bcf7-1b49cd50d123

        :param address: str, AddressRange, AddressCell or a tuple or list
            or iterable of these three
        :param iterations: maximum number of iterations to compute. If not
            specified use the value from the workbook.
        :param tolerance: maximum change, if any calculated value changes by
            more than this, another iteration will be performed. If not
            specified use the value from the workbook.
        :return: evaluated value/values
        """
        """TODO: Implement this function"""
        from pycel.excelutil import iterative_eval_tracker
        
        # Set up iterative evaluation
        if iterations is not None:
            iterative_eval_tracker.max_iterations = iterations
        if tolerance is not None:
            iterative_eval_tracker.tolerance = tolerance
        
        # Get all cells that might be involved in iteration
        cells_to_evaluate = []
        if isinstance(address, (tuple, list)):
            for addr in address:
                if isinstance(addr, str):
                    addr = AddressCell(addr)
                cell = self._cells.get(str(addr))
                if cell:
                    cells_to_evaluate.append(cell)
        elif isinstance(address, AddressRange):
            for addr in address:
                cell = self._cells.get(str(addr))
                if cell:
                    cells_to_evaluate.append(cell)
        else:
            if isinstance(address, str):
                address = AddressCell(address)
            cell = self._cells.get(str(address))
            if cell:
                cells_to_evaluate.append(cell)
        
        # Mark cells as needing calculation
        for cell in cells_to_evaluate:
            cell.start_calcs()
        
        # Iterate
        max_iter = iterative_eval_tracker.max_iterations
        for _ in range(max_iter):
            # Evaluate all cells
            for cell in cells_to_evaluate:
                if cell.needs_calc and cell.formula:
                    try:
                        result = cell.formula.evaluate()
                        cell.value = result
                    except Exception as e:
                        pycel_logger.error(f"Error in iterative eval: {e}")
            
            # Check if we're done
            if not iterative_eval_tracker.wip_cells:
                break
        
        # Return the final value
        if isinstance(address, AddressRange):
            return self._evaluate_range(address)
        elif isinstance(address, (tuple, list)):
            return [self._evaluate(addr) for addr in address]
        else:
            return self._evaluate(address)

    def _gen_graph(self, seed, recursed=False):
        """Given a starting point (e.g., A6, or A3:B7) on a particular sheet,
        generate a Spreadsheet instance that captures the logic and control
        flow of the equations.
        """
        """TODO: Implement this function"""
        if self._graph is None:
            self._graph = nx.DiGraph()
        
        if seed is None:
            # Build graph from all cells
            for cell in self._cells.values():
                self._add_cell_to_graph(cell)
        else:
            if isinstance(seed, str):
                seed = AddressCell(seed)
            
            # Make cells from the seed
            self._make_cells(seed)
            
            # Add cells to graph
            for addr in seed if isinstance(seed, AddressRange) else [seed]:
                cell = self._cells.get(str(addr))
                if cell:
                    self._add_cell_to_graph(cell)
        
        return self._graph

    def _add_cell_to_graph(self, cell):
        """Add a cell and its dependencies to the graph"""
        if cell not in self._graph:
            self._graph.add_node(cell)
        
        if cell.formula:
            for needed_addr in cell.formula.needed_addresses:
                needed_cell = self._cells.get(str(needed_addr))
                if needed_cell:
                    if needed_cell not in self._graph:
                        self._add_cell_to_graph(needed_cell)
                    self._graph.add_edge(needed_cell, cell)

    def _process_gen_graph(self):
        """TODO: Implement this function"""
        if self._graph is None:
            self._gen_graph(None)
        
        # Could do additional processing here like finding cycles,
        # optimizing the graph, etc.
        pass

    def eval_conditional_formats(self, address):
        """Evaluate the conditional format (formulas) for a cell or cells

        returns the conditional format id which is the key for the dict:
          ExcelCompiler.conditional_formats

        NOTE: conditional_formats are not saved in the persistent formats.
              If needed they can be hand serialized into "extra_data"

        :param address: str, AddressRange, AddressCell or a tuple or list
            or iterable of these three
        :return: evaluated objects ids
        """
        """TODO: Implement this function"""
        if self._excel is None:
            return []
        
        if isinstance(address, str):
            address = AddressCell(address)
        
        # Get conditional formats from Excel
        cf_rules = self._excel.get_conditional_formats(address)
        
        result = []
        for rule_id, rule in cf_rules.items():
            if rule.get('formula'):
                # Evaluate the formula
                try:
                    eval_result = self._evaluate(rule['formula'])
                    result.append(rule_id)
                except Exception as e:
                    pycel_logger.error(f"Error evaluating conditional format: {e}")
        
        return result


class _CellBase:

    value = None

    def __init__(self, address=None, formula='', excel=None):
        formula_is_python_code = excel is None or isinstance(
            excel, _CompiledImporter)
        self.formula = formula and ExcelFormula(
            formula, cell=self,
            formula_is_python_code=formula_is_python_code) or None

        if isinstance(excel, _CompiledImporter):
            excel = None
        self.excel = excel
        self.address = AddressRange(address)

    @property
    def sheet(self):
        return self.address.sheet

    @property
    def python_code(self):
        return self.formula and self.formula.python_code

    @property
    def needs_calc(self):
        return self.value is None

    def close_enough(self, value, rel=0.00001, tol=None):
        if isinstance(self.value, Number) and isinstance(value, Number):
            if tol is not None:
                return abs(value - self.value) < (1 + rel) * tol
            elif value and self.value:
                return math.isclose(self.value, value, rel_tol=rel)
            else:
                return math.isclose(self.value, value, abs_tol=1e-8)
        else:
            return self.value == value


class _CellRange(_CellBase):
    # TODO: only supports rectangular ranges

    def __init__(self, data, excel=None):
        formula = None
        if data.formula and isinstance(data.formula, str):
            formula = data.formula
            if formula.startswith('={') and formula[-1] == '}':
                formula = '=' + formula[2:-1]

        super().__init__(address=data.address, formula=formula, excel=excel)
        if not self.address.sheet:
            raise ValueError(f"Must pass in a sheet: {self.address}")

        self.addresses = data.address.resolve_range
        self.size = data.address.size
        self.value = None

    def __getstate__(self):
        state = dict(self.__dict__)
        state['excel'] = None
        return state

    def __repr__(self):
        return str(self.address)

    __str__ = __repr__

    def __iter__(self):
        return flatten(self.addresses)

    @property
    def serialize(self):
        # Ranges with formulas need to be serialized
        return bool(self.formula)

    @property
    def needed_addresses(self):
        return self.formula and self.formula.needed_addresses or iter(self)

    def cells_to_build(self, data):
        assert isinstance(data.formula, tuple)
        return zip(  # pragma: no branch
            self,  # address
            flatten(v for row in data.values for v in row),  # value
            flatten(f for row in data.formula for f in row)  # formula
        )


class _Cell(_CellBase):
    ctr = 0
    serialize = True

    @classmethod
    def next_id(cls):
        cls.ctr += 1
        return cls.ctr

    def __init__(self, address, value=None, formula='', excel=None):
        super().__init__(address=address, formula=formula, excel=excel)

        self.value = value

        # every cell has a unique id
        self.id = _Cell.next_id()

    def __getstate__(self):
        state = dict(self.__dict__)
        state['excel'] = None
        return state

    def __repr__(self):
        return f"{self.address} -> {self.formula or self.value}"

    __str__ = __repr__

    @property
    def needed_addresses(self):
        return self.formula and self.formula.needed_addresses or ()


class _CycleCell(_Cell):
    """Cell which participates in a iterative calculation

    For non iterative (non-cyclic) excel sheets we use reset() (set value
    to None), then calc anything that is None.  But for iterative (cyclic)
    excel sheets the inputs to a cell could potentially change anytime, so
    we need to calc everything all the time.

    While it would be possible to break things done further to cyclic and
    non-cyclic sections of the graph, and then only iterate on the cyclic
    sections, implemented here is a simpler algorithm:

    1. Start at the top of eval tree (cell to evaluate)
    2. Mark the cell in question as being a work in progress (WIP)
    3. Eval (ie: calc the lambda for) the cell.  The will cause other
       cells to be evaluated
    4. If the value of a  cell that is WIP is needed, then we have a loop.
       Use the previous value, and do not descend any farther on the tree.
    5. After evaluating a cell, check if the value changed by more that
       the allowed tolerance, if so note the cell as needing more evals
    """

    def __init__(self, *args, **kwargs):
        self._value = None
        self._prev_value = None
        self.wip = False
        super().__init__(*args, **kwargs)

    @property
    def value(self):
        if self.wip:
            return self._prev_value
        else:
            return self._value

    @value.setter
    def value(self, a_value):
        iterative_eval_tracker.calced(self)
        self.wip = False
        self._value = a_value
        if not self.close_enough(
                self._prev_value, tol=iterative_eval_tracker.tolerance):
            iterative_eval_tracker.wip(self)

    def start_calcs(self):
        self.wip = True
        self._prev_value = self._value

    @property
    def needs_calc(self):
        return not self.wip and not iterative_eval_tracker.is_calced(self)


class _CompiledImporter:
    """Emulate the excel_wrapper for serialized files"""
    def __init__(self, filename, file_data):
        # take the workbook filename from the deserialized data if available
        # otherwise the passed in filename
        self.filename = file_data.get(
            'filename', filename.rsplit('.', maxsplit=1)[0])
        self.cell_map = file_data['cell_map']
        self.compiler = None

    def get_range(self, address):
        cell = self._get_cell(address)

        if not address.is_range:
            return cell

        elif address.is_unbounded_range:
            # this is a unbounded range to range mapping, disassemble
            formula = cell.formula
            assert formula.startswith(REF_START)
            assert formula.endswith(REF_END)
            ref_addr = formula[len(REF_START):-len(REF_END)]
            return self.get_range(AddressRange(ref_addr))

        elif cell.formula:
            return cell

        else:
            # need to map col or row ranges to a specific range
            addresses = address.resolve_range

            cells = [[self._get_cell(addr) for addr in row]
                     for row in addresses]
            values = [[c.values for c in row] for row in cells]

            return ExcelOpxWrapper.RangeData(address, None, values)

    def _get_cell(self, address):
        cell_value = self.cell_map.get(str(address))

        if cell_value is None:
            return ExcelOpxWrapper.RangeData(address, '', None)

        elif isinstance(cell_value, str) and cell_value.startswith('='):
            return ExcelOpxWrapper.RangeData(address, cell_value, None)

        else:
            return ExcelOpxWrapper.RangeData(address, '', cell_value)
