# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

"""
Python equivalents of text excel functions (lower, upper, etc.)
"""
import collections
import itertools as it
import locale
import re
from enum import Enum
from typing import Iterable, List

from pycel.excelutil import (
    coerce_to_number,
    coerce_to_string,
    ERROR_CODES,
    flatten,
    VALUE_ERROR,
)
from pycel.lib.date_time import DateTimeFormatter
from pycel.lib.function_helpers import excel_helper

RE_MULTI_SPACE = re.compile(' +')


class TextFormat:
    Element = collections.namedtuple('Element', 'position code next_code char')
    Token = collections.namedtuple('Token', 'token type position')
    Tokenized = collections.namedtuple('Tokenized',
        'tokens types decimal thousands percents')
    FORMAT_MISC = set("$+(:^'{<=-/)!&~}> ")
    FORMAT_NUMBER = set('0#?.,%')
    FORMAT_PLACEHOLDER = set('#0?')
    DIGITS = set('0123456789')
    NUMBER_TOKEN_MATCH = {'#': None, '0': '0', '?': '0'}


    class TokenType(Enum):
        STRING = 1
        NUMBER = 2
        DATETIME = 3
        AM_PM = 4
        REPLACE = 5
    FORMAT_TYPES = {TokenType.DATETIME, TokenType.NUMBER, TokenType.REPLACE}

    def __init__(self, format: str):
        """Initialize the TextFormat with a format string"""
        self.format = format
        self._tokenized = None
        if format:
            tokenized_list = list(self._tokenize_format(format))
            if tokenized_list:
                self._tokenized = tokenized_list[0]

    @classmethod
    def _find_am_pm(cls, element, format, stream):
        """Find AM/PM in the format string"""
        if element.code in ('a', 'A', 'p', 'P', 'm', 'M'):
            # Look for AM/PM pattern
            chars = []
            pos = element.position
            while pos < len(format):
                c = format[pos].lower()
                if c in ('a', 'p', 'm'):
                    chars.append(format[pos])
                    pos += 1
                else:
                    break
            
            if len(chars) >= 2:
                ampm = ''.join(chars).lower()
                if ampm in ('am', 'pm', 'a/p', 'a.m.', 'p.m.'):
                    return True
        return False

    @classmethod
    def _get_matching_codes(cls, element, stream, eos_allowed=True):
        """Get matching codes for the current element"""
        code = element.code
        matching = []
        
        for el in stream:
            if el.code == code:
                matching.append(el)
            elif el.code == '_':
                # Skip next character
                continue
            elif el.code == '*':
                # Repeat character - just skip
                continue
            elif code in cls.FORMAT_PLACEHOLDER and el.code in cls.FORMAT_PLACEHOLDER:
                matching.append(el)
            elif code in cls.FORMAT_NUMBER and el.code in cls.FORMAT_NUMBER:
                matching.append(el)
            elif el.code in cls.FORMAT_MISC:
                matching.append(el)
            else:
                break
        
        return matching

    def _tokenize_format(self, format: str):
        """Break up the tokens by type and section"""
        # Split by semicolon to get different sections (positive, negative, zero, text)
        sections = format.split(';')
        
        for section in sections:
            if not section:
                continue
                
            tokens = []
            types = []
            i = 0
            section_lower = section.lower()
            
            # Check for date/time patterns
            is_datetime = any(x in section_lower for x in ['d', 'y', 'm', 'h', 's'])
            is_number = any(x in section for x in ['0', '#', '?'])
            
            while i < len(section):
                char = section[i]
                char_lower = char.lower()
                
                # Check for AM/PM
                if char_lower == 'a' or char_lower == 'p':
                    # Look ahead for AM/PM
                    remaining = section_lower[i:]
                    if remaining.startswith('am/pm') or remaining.startswith('a/p'):
                        tokens.append(section[i:i+5])
                        types.append(self.TokenType.AM_PM)
                        i += 5
                        continue
                    elif remaining.startswith('am') or remaining.startswith('pm'):
                        tokens.append(section[i:i+2])
                        types.append(self.TokenType.AM_PM)
                        i += 2
                        continue
                    elif remaining.startswith('a.m.') or remaining.startswith('p.m.'):
                        tokens.append(section[i:i+4])
                        types.append(self.TokenType.AM_PM)
                        i += 4
                        continue
                
                # Check for date/time codes
                if char_lower in ('d', 'y', 'm', 'h', 's', 'g'):
                    # Collect consecutive date/time characters
                    j = i
                    while j < len(section) and section[j].lower() in ('d', 'y', 'm', 'h', 's', 'g'):
                        j += 1
                    tokens.append(section[i:j])
                    types.append(self.TokenType.DATETIME)
                    i = j
                    continue
                
                # Check for number format codes
                if char in self.FORMAT_NUMBER or char in self.FORMAT_PLACEHOLDER:
                    j = i
                    while j < len(section) and (section[j] in self.FORMAT_NUMBER or section[j] in self.FORMAT_PLACEHOLDER):
                        j += 1
                    tokens.append(section[i:j])
                    types.append(self.TokenType.NUMBER)
                    i = j
                    continue
                
                # Check for escape sequences and special characters
                if char == '"':
                    # Find closing quote
                    j = i + 1
                    while j < len(section) and section[j] != '"':
                        j += 1
                    tokens.append(section[i:j+1])
                    types.append(self.TokenType.STRING)
                    i = j + 1
                    continue
                
                if char == '\\':
                    # Escape single character
                    tokens.append(section[i:i+1])
                    types.append(self.TokenType.STRING)
                    i += 1
                    continue
                
                if char == '*':
                    tokens.append(char)
                    types.append(self.TokenType.REPLACE)
                    i += 1
                    continue
                
                if char == '_':
                    tokens.append(char)
                    types.append(self.TokenType.REPLACE)
                    i += 1
                    continue
                
                # Default: treat as string
                tokens.append(char)
                types.append(self.TokenType.STRING)
                i += 1
            
            # Determine decimal and thousands separators
            decimal = None
            thousands = None
            percents = False
            
            for token, token_type in zip(tokens, types):
                if token_type == self.TokenType.NUMBER:
                    if '.' in token:
                        decimal = token.find('.')
                    if ',' in token:
                        thousands = True
                    if '%' in token:
                        percents = True
            
            yield self._finalize_tokenize(tokens, decimal, thousands, percents)

    @classmethod
    def _finalize_tokenize(cls, tokens, decimal, thousands, percents):
        """Finalize tokenization"""
        return cls.Tokenized(
            tokens=tokens,
            types=tuple(tokens) if isinstance(tokens, list) else tokens,
            decimal=decimal,
            thousands=thousands,
            percents=percents
        )

    def format_value(self, data):
        """Format a value according to the format string"""
        if self._tokenized is None:
            return str(data)
        
        # Handle different data types
        if isinstance(data, bool):
            return 'TRUE' if data else 'FALSE'
        
        if isinstance(data, str):
            # For text, just return the text
            return str(data)
        
        # Try to convert to number
        try:
            number_value = float(data)
            return self._number_converter(number_value, self._tokenized)
        except (ValueError, TypeError):
            # Not a number, return as string
            return str(data)

    def _number_converter(self, number_value, tokenized):
        """Convert a number using the tokenized format"""
        tokens = tokenized.tokens
        types = tokenized.types
        
        # Handle negative numbers
        is_negative = number_value < 0
        number_value = abs(number_value)
        
        # Handle percentage
        if tokenized.percents:
            number_value = number_value * 100
        
        # Split into integer and decimal parts
        str_value = str(number_value)
        if '.' in str_value:
            int_part, dec_part = str_value.split('.')
        else:
            int_part = str_value
            dec_part = ''
        
        # Process tokens
        result = []
        has_decimal = False
        has_thousands = False
        
        for i, (token, token_type) in enumerate(zip(tokens, types)):
            if token_type == self.TokenType.NUMBER:
                # Determine if this is left or right of decimal
                if '.' in token:
                    has_decimal = True
                    # Split around decimal
                    int_tokens, dec_tokens = token.split('.', 1)
                    result.append(self._number_token_converter(int_tokens, int_part, left_side=True))
                    result.append('.')
                    result.append(self._number_token_converter(dec_tokens, dec_part, left_side=False))
                elif ',' in token:
                    # Thousands separator
                    has_thousands = True
                    # Count commas to determine grouping
                    comma_count = token.count(',')
                    # Format integer part with thousands separators
                    formatted_int = self._format_thousands(int_part, comma_count)
                    result.append(formatted_int)
                else:
                    # Regular number token
                    if has_decimal or '.' in str(token):
                        result.append(self._number_token_converter(token, dec_part if has_decimal else '', left_side=False))
                    else:
                        result.append(self._number_token_converter(token, int_part, left_side=True))
            elif token_type == self.TokenType.STRING:
                # Remove quotes from string literals
                if token.startswith('"') and token.endswith('"'):
                    result.append(token[1:-1])
                elif token == '*':
                    # Skip - handled elsewhere
                    pass
                elif token == '_':
                    # Skip - handled elsewhere
                    pass
                else:
                    result.append(token)
            elif token_type == self.TokenType.REPLACE:
                if token == '*':
                    # Repeat next character
                    if i + 1 < len(tokens):
                        next_token = tokens[i + 1]
                        if next_token != '*':
                            result.append(next_token)
                elif token == '_':
                    # Skip one character width
                    pass
            elif token_type == self.TokenType.AM_PM:
                # Handle AM/PM
                pass  # Simplified - would need time handling
            else:
                result.append(str(token))
        
        output = ''.join(str(x) for x in result)
        
        # Add negative sign if needed
        if is_negative:
            output = '-' + output
        
        return output

    def _number_token_converter(self, tokens, number, left_side=False):
        """Convert number tokens to formatted string"""
        if not tokens:
            return ''
        
        # Count placeholders
        placeholder_count = sum(1 for c in tokens if c in self.FORMAT_PLACEHOLDER)
        
        if left_side:
            # Left side of decimal - integer part
            if len(number) > placeholder_count:
                # Number is longer than placeholder - show all digits
                return number
            elif len(number) == placeholder_count:
                return number
            else:
                # Pad with zeros or spaces
                result = number.zfill(placeholder_count)
                # Replace leading zeros with spaces if using '?'
                if '?' in tokens:
                    result = result.rjust(placeholder_count, ' ')
                return result
        else:
            # Right side of decimal - decimal part
            if len(number) > placeholder_count:
                # Truncate to placeholder length
                return number[:placeholder_count]
            elif len(number) < placeholder_count:
                # Pad with zeros
                return number.ljust(placeholder_count, '0')
            else:
                return number

    def _format_thousands(self, int_part, comma_count):
        """Format integer with thousands separators"""
        if not int_part:
            return ''
        
        # Add commas as thousands separators
        result = []
        num_digits = len(int_part)
        
        # Calculate group size (usually 3)
        # More commas = more groups
        for i, digit in enumerate(reversed(int_part)):
            if i > 0 and i % 3 == 0:
                result.insert(0, ',')
            result.insert(0, digit)
        
        return ''.join(result)


# def asc(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   asc-function-0b6abf1c-c663-4004-a964-ebc00b723266


# def bahttext(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c


# def char(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   char-function-bbd249c8-b36e-4a91-8017-1c133f9b837a


# def clean(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   clean-function-26f3d7c5-475f-4a9c-90e5-4b8ba987ba41


# def code(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   code-function-c32b692b-2ed0-4a04-bdd9-75640144b928


def concat(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   concat-function-9b1a9a3f-94ff-41af-9736-694cbd6b4ca2
    return concatenate(*tuple(flatten(args)))


def concatenate(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   CONCATENATE-function-8F8AE884-2CA8-4F7A-B093-75D702BEA31D
    if tuple(flatten(args)) != args:
        return VALUE_ERROR

    error = next((x for x in args if x in ERROR_CODES), None)
    if error:
        return error

    return ''.join(coerce_to_string(a) for a in args)


# def dbcs(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   dbcs-function-a4025e73-63d2-4958-9423-21a24794c9e5


# def dollar(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611


@excel_helper(cse_params=(0, 1), str_params=(0, 1))
def exact(text1, text2):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   exact-function-d3087698-fc15-4a15-9631-12575cf29926
    if text1 == text2:
        return True
    return False


@excel_helper(cse_params=(0, 1, 2), number_params=2, str_params=(0, 1))
def find(find_text, within_text, start_num=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   FIND-FINDB-functions-C7912941-AF2A-4BDF-A553-D0D89B0A0628
    found = within_text.find(find_text, start_num - 1)
    if found == -1:
        return VALUE_ERROR
    else:
        return found + 1


# def findb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   find-findb-functions-c7912941-af2a-4bdf-a553-d0d89b0a0628


# def fixed(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a


# def jis(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   jis-function-b72fb1a7-ba52-448a-b7d3-d2610868b7e2


@excel_helper(cse_params=(0, 1), number_params=1, str_params=0)
def left(text, num_chars=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   LEFT-LEFTB-functions-9203D2D2-7960-479B-84C6-1EA52B99640C
    if num_chars < 0:
        return VALUE_ERROR
    else:
        return str(text)[:int(num_chars)]


# def leftb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   left-leftb-functions-9203d2d2-7960-479b-84c6-1ea52b99640c


@excel_helper(cse_params=0)
def len_(arg):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb
    return 0 if arg is None else len(str(arg))


# def lenb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb


@excel_helper(cse_params=0, str_params=0)
def lower(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   lower-function-3f21df02-a80c-44b2-afaf-81358f9fdeb4
    return text.lower()


@excel_helper(cse_params=-1, number_params=(1, 2), str_params=0)
def mid(text, start_num, num_chars):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   MID-MIDB-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028

    if start_num < 1 or num_chars < 0:
        return VALUE_ERROR

    start_num = int(start_num) - 1

    return str(text)[start_num:start_num + int(num_chars)]


# def midb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028


# def numbervalue(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   numbervalue-function-1b05c8cf-2bfa-4437-af70-596c7ea7d879


# def phonetic(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   phonetic-function-9a329dac-0c0f-42f8-9a55-639086988554


# def proper(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   proper-function-52a5a283-e8b2-49be-8506-b2887b889f94


@excel_helper(cse_params=-1, number_params=(1, 2), str_params=(0, 3))
def replace(old_text, start_num, num_chars, new_text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   replace-replaceb-functions-8d799074-2425-4a8a-84bc-82472868878a
    start_num = int(start_num) - 1
    num_chars = int(num_chars)
    if start_num < 0 or num_chars < 0:
        return VALUE_ERROR
    return f'{old_text[:start_num]}{new_text}{old_text[start_num + num_chars:]}'


# def replaceb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   replace-replaceb-functions-8d799074-2425-4a8a-84bc-82472868878a


# def rept(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   rept-function-04c4d778-e712-43b4-9c15-d656582bb061


@excel_helper(cse_params=(0, 1), number_params=1, str_params=0)
def right(text, num_chars=1):
    # Excel reference:  https://support.microsoft.com/en-us/office/
    #   RIGHT-RIGHTB-functions-240267EE-9AFA-4639-A02B-F19E1786CF2F

    if num_chars < 0:
        return VALUE_ERROR
    elif num_chars == 0:
        return ''
    else:
        return str(text)[-int(num_chars):]


# def rightb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   right-rightb-functions-240267ee-9afa-4639-a02b-f19e1786cf2f


# def search(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   search-searchb-functions-9ab04538-0e55-4719-a72e-b6f54513b495


# def searchb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   search-searchb-functions-9ab04538-0e55-4719-a72e-b6f54513b495


@excel_helper(cse_params=-1, str_params=(0, 1, 2))
def substitute(text, old_text, new_text, instance_num=None):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332
    if instance_num is None:
        return text.replace(old_text, new_text)

    if isinstance(instance_num, bool):
        return VALUE_ERROR

    try:
        instance_num = int(instance_num)
    except ValueError:
        return VALUE_ERROR

    if instance_num <= 0:
        return VALUE_ERROR

    start = 0
    while instance_num > 1:
        new_start = text[start:].find(old_text)
        if new_start == -1:
            return text
        instance_num -= 1
        start += new_start + len(old_text)
    replaced = text[start:].replace(old_text, new_text, 1)
    return f'{text[:start]}{replaced}'


# def t(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   t-function-fb83aeec-45e7-4924-af95-53e073541228


@excel_helper(cse_params=0, str_params=1)
def text(text_value, value_format):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c
    if isinstance(text_value, bool):
        text_value = 'TRUE' if text_value else 'FALSE'
    return TextFormat(value_format).format_value(text_value)


# def textjoin(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   textjoin-function-357b449a-ec91-49d0-80c3-0e8fc845691c


@excel_helper(cse_params=0, str_params=0)
def trim(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9
    return RE_MULTI_SPACE.sub(' ', text)


# def unichar(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   unichar-function-ffeb64f5-f131-44c6-b332-5cd72f0659b8


# def unicode(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   unicode-function-adb74aaa-a2a5-4dde-aff6-966e4e81f16f


@excel_helper(cse_params=0, str_params=0)
def upper(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   upper-function-c11f29b3-d1a3-4537-8df6-04d0049963d6
    return text.upper()


@excel_helper(cse_params=0)
def value(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   VALUE-function-257D0108-07DC-437D-AE1C-BC2D3953D8C2
    if isinstance(text, bool):
        return VALUE_ERROR
    if text is None:
        return 0
    try:
        return float(text)
    except ValueError:
        return VALUE_ERROR


# Older mappings for excel functions that match Python built-in and keywords
x_len = len_
