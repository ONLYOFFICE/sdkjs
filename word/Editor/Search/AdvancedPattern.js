/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU AGPL
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/**
 * Advanced search pattern engine for Word documents.
 * Supports Microsoft Word wildcard syntax and JavaScript regular expressions,
 * including capture-group substitutions in the replacement text.
 */

"use strict";

(function(window)
{
	var SEARCH_MODE_NORMAL   = 0;
	var SEARCH_MODE_WILDCARD = 1;
	var SEARCH_MODE_REGEXP   = 2;

	// Private Use Area code points used as unique one-code-unit tokens for
	// non-character search elements (tab, paragraph mark, etc.).
	var SPECIAL_BASE = 0xE000;

	// Order matters: predicates are checked from most specific to least specific.
	var SPECIAL_DEFS = [
		{ pred : 'IsParaEnd',              notation : '^p', code : 0x01 },
		{ pred : 'IsTab',                  notation : '^t', code : 0x02 },
		{ pred : 'IsNewLine',              notation : '^l', code : 0x03 },
		{ pred : 'IsColumnBreak',          notation : '^n', code : 0x04 },
		{ pred : 'IsEndnoteMark',          notation : '^e', code : 0x05 },
		{ pred : 'IsField',                notation : '^d', code : 0x06 },
		{ pred : 'IsFootnoteMark',         notation : '^f', code : 0x07 },
		{ pred : 'IsGraphicObject',        notation : '^g', code : 0x08 },
		{ pred : 'IsPageBreak',            notation : '^m', code : 0x09 },
		{ pred : 'IsNonBreakingHyphen',    notation : '^~', code : 0x0A },
		{ pred : 'IsNonBreakingSpace',     notation : '^s', code : 0x0B },
		{ pred : 'IsEmDash',               notation : '^+', code : 0x0C },
		{ pred : 'IsEnDash',               notation : '^=', code : 0x0D },
		{ pred : 'IsSectionCharacter',     notation : '^%', code : 0x0E },
		{ pred : 'IsParagraphCharacter',   notation : '^v', code : 0x0F },
		{ pred : 'IsAnyDash',              notation : '^y', code : 0x10 }
	];

	var TOKEN_TO_NOTATION = {};
	var NOTATION_TO_TOKEN = {};
	for (var _i = 0; _i < SPECIAL_DEFS.length; ++_i)
	{
		var _def = SPECIAL_DEFS[_i];
		var _token = String.fromCharCode(SPECIAL_BASE + _def.code);
		TOKEN_TO_NOTATION[_token] = _def.notation;
		NOTATION_TO_TOKEN[_def.notation] = _token;
	}

	function EscapeRegExp(s)
	{
		return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	}

	function ElementToToken(oElement)
	{
		if (!oElement)
			return '';

		if (oElement.IsChar && oElement.IsChar())
			return String.fromCodePoint(oElement.GetValue());

		for (var i = 0; i < SPECIAL_DEFS.length; ++i)
		{
			var def = SPECIAL_DEFS[i];
			if (oElement[def.pred] && oElement[def.pred]())
				return String.fromCharCode(SPECIAL_BASE + def.code);
		}

		return '';
	}

	function ElementToNotation(oElement)
	{
		if (!oElement)
			return '';

		if (oElement.IsChar && oElement.IsChar())
		{
			var nValue = oElement.GetValue();
			if (0x2D === nValue)
				return '-';
			return String.fromCodePoint(nValue);
		}

		for (var i = 0; i < SPECIAL_DEFS.length; ++i)
		{
			var def = SPECIAL_DEFS[i];
			if (oElement[def.pred] && oElement[def.pred]())
				return def.notation;
		}

		return '';
	}

	function VirtualToNotation(s)
	{
		var out = '';
		for (var i = 0; i < s.length; ++i)
			out += (TOKEN_TO_NOTATION[s.charAt(i)] || s.charAt(i));
		return out;
	}

	/**
	 * Convert a special search element (from CSearchPatternEngine) into a
	 * regular-expression fragment that matches its corresponding stream token.
	 */
	function SpecialElementToRegExp(oSpecial)
	{
		for (var i = 0; i < SPECIAL_DEFS.length; ++i)
		{
			var def = SPECIAL_DEFS[i];
			if (oSpecial[def.pred] && oSpecial[def.pred]())
				return EscapeRegExp(String.fromCharCode(SPECIAL_BASE + def.code));
		}

		if (oSpecial.IsAnySymbol && oSpecial.IsAnySymbol())
			return '[\\s\\S]';
		if (oSpecial.IsAnyDigit && oSpecial.IsAnyDigit())
			return '[0-9]';
		if (oSpecial.IsAnyLetter && oSpecial.IsAnyLetter())
			return '[^\\W\\d_]';
		if (oSpecial.IsAnySpace && oSpecial.IsAnySpace())
			return '(?:\\s|' + EscapeRegExp(String.fromCharCode(SPECIAL_BASE + 0x0B)) + ')';
		if (oSpecial.IsAnyDash && oSpecial.IsAnyDash())
			return '[-' + EscapeRegExp(String.fromCharCode(SPECIAL_BASE + 0x0A))
				+ EscapeRegExp(String.fromCharCode(SPECIAL_BASE + 0x0C))
				+ EscapeRegExp(String.fromCharCode(SPECIAL_BASE + 0x0D)) + ']';

		return null;
	}

	/**
	 * Translate Microsoft Word wildcard syntax into a JavaScript RegExp source.
	 * Supported wildcards:  ?  *  [abc] [a-z] [!abc]  {n,} {n,m}  @  <  >  ( )
	 *                       \escape  ^# ^$ ^? ^t ^p ^l ^w ^s ^~ ^+ ^= ...
	 */
	function WildcardToRegExp(sPattern)
	{
		var out = '';
		var i = 0;
		var nLen = sPattern.length;
		var bQuantifiable = false;
		var nGroupDepth = 0;

		while (i < nLen)
		{
			var ch = sPattern.charAt(i);

			// Backslash escapes the next wildcard character
			if ('\\' === ch)
			{
				if (i + 1 >= nLen)
					throw new Error('Trailing backslash');
				out += EscapeRegExp(sPattern.charAt(i + 1));
				bQuantifiable = true;
				i += 2;
				continue;
			}

			// Word special characters (^p, ^t, ^#, ^$, ^?, ...)
			if ('^' === ch)
			{
				if (i + 1 < nLen)
				{
					var nNext = sPattern.codePointAt(i + 1);
					var oEngine = window.AscCommonWord && window.AscCommonWord.CSearchPatternEngine;
					var oSpecial = (oEngine && oEngine.GetSpecialElement
						? oEngine.GetSpecialElement(nNext) : null);
					var sSpec = oSpecial ? SpecialElementToRegExp(oSpecial) : null;
					if (sSpec)
					{
						out += '(?:' + sSpec + ')';
						bQuantifiable = true;
						i += 1 + (nNext > 0xFFFF ? 2 : 1);
						continue;
					}
				}
				out += '\\^';
				bQuantifiable = true;
				i++;
				continue;
			}

			// Any string of characters
			if ('*' === ch)
			{
				out += '[\\s\\S]*';
				bQuantifiable = false;
				i++;
				continue;
			}

			// Any single character
			if ('?' === ch)
			{
				out += '[\\s\\S]';
				bQuantifiable = true;
				i++;
				continue;
			}

			// One or more of the preceding expression
			if ('@' === ch)
			{
				if (!bQuantifiable)
					throw new Error('"@" must follow a character, set or group');
				out += '+';
				bQuantifiable = false;
				i++;
				continue;
			}

			// Repetition: {n}, {n,}, {n,m}
			if ('{' === ch)
			{
				var mQuant = /^\{(\d+)(?:,(\d*))?\}/.exec(sPattern.substr(i));
				if (!mQuant)
					throw new Error('Invalid repetition expression');
				var nMin = parseInt(mQuant[1], 10);
				var nMax = (undefined !== mQuant[2] && '' !== mQuant[2]) ? parseInt(mQuant[2], 10) : -1;
				if (nMin > 1000 || (nMax >= 0 && (nMax > 1000 || nMax < nMin)))
					throw new Error('Repetition count out of range');
				if (!bQuantifiable)
					throw new Error('"{...}" must follow a character, set or group');
				out += mQuant[0];
				bQuantifiable = false;
				i += mQuant[0].length;
				continue;
			}

			// Beginning / end of word
			if ('<' === ch)
			{
				out += '(?=\\w)\\b';
				bQuantifiable = false;
				i++;
				continue;
			}
			if ('>' === ch)
			{
				out += '(?<=\\w)\\b';
				bQuantifiable = false;
				i++;
				continue;
			}

			// Character set: [abc], [a-z], [!abc]
			if ('[' === ch)
			{
				var j = i + 1;
				var sClass = '[';
				if (j < nLen && '!' === sPattern.charAt(j))
				{
					sClass += '^';
					j++;
				}
				var bHasContent = false;
				var bClosed = false;
				while (j < nLen)
				{
					var c = sPattern.charAt(j);
					if ('\\' === c)
					{
						if (j + 1 >= nLen)
							throw new Error('Unterminated escape in character set');
						sClass += EscapeRegExp(sPattern.charAt(j + 1));
						bHasContent = true;
						j += 2;
						continue;
					}
					if (']' === c)
					{
						if (!bHasContent)
						{
							sClass += '\\]';
							bHasContent = true;
							j++;
							continue;
						}
						sClass += ']';
						bClosed = true;
						j++;
						break;
					}
					sClass += ('^' === c ? '\\^' : EscapeRegExp(c));
					bHasContent = true;
					j++;
				}
				if (!bClosed)
					throw new Error('Unterminated character set');
				out += sClass;
				bQuantifiable = true;
				i = j;
				continue;
			}

			// Grouping (capturing group, compatible with \1..\9 replacement)
			if ('(' === ch)
			{
				out += '(';
				nGroupDepth++;
				bQuantifiable = false;
				i++;
				continue;
			}
			if (')' === ch)
			{
				if (nGroupDepth <= 0)
					throw new Error('Unmatched ")"');
				out += ')';
				nGroupDepth--;
				bQuantifiable = true;
				i++;
				continue;
			}

			// Literal character (surrogate pairs preserved)
			var cp = sPattern.codePointAt(i);
			out += EscapeRegExp(String.fromCodePoint(cp));
			bQuantifiable = true;
			i += cp > 0xFFFF ? 2 : 1;
		}

		if (nGroupDepth > 0)
			throw new Error('Unmatched "("');

		return out;
	}

	function ExpandReplacement(sTemplate, oMatch, nMode)
	{
		if (!sTemplate)
			return '';

		var out = '';
		var i = 0;
		var nLen = sTemplate.length;

		if (SEARCH_MODE_WILDCARD === nMode)
		{
			while (i < nLen)
			{
				var ch = sTemplate.charAt(i);
				if ('\\' === ch && i + 1 < nLen)
				{
					var d = sTemplate.charAt(i + 1);
					if (d >= '1' && d <= '9')
					{
						var nGroup = parseInt(d, 10);
						out += (oMatch.captures[nGroup - 1] || '');
						i += 2;
						continue;
					}
					out += d;
					i += 2;
					continue;
				}
				if ('^' === ch && i + 1 < nLen)
				{
					var next = sTemplate.charAt(i + 1);
					if ('&' === next)
					{
						out += oMatch.text;
						i += 2;
						continue;
					}
					if ('^' === next)
					{
						out += '^';
						i += 2;
						continue;
					}
				}
				out += ch;
				i++;
			}
		}
		else if (SEARCH_MODE_REGEXP === nMode)
		{
			while (i < nLen)
			{
				var ch2 = sTemplate.charAt(i);
				if ('$' === ch2 && i + 1 < nLen)
				{
					var n = sTemplate.charAt(i + 1);
					if ('$' === n)
					{
						out += '$';
						i += 2;
						continue;
					}
					if ('<' === n)
					{
						var nClose = sTemplate.indexOf('>', i + 2);
						if (nClose !== -1)
						{
							var sName = sTemplate.slice(i + 2, nClose);
							if (oMatch.groups && Object.prototype.hasOwnProperty.call(oMatch.groups, sName))
							{
								out += (oMatch.groups[sName] || '');
								i = nClose + 1;
								continue;
							}
						}
					}
					if ('&' === n)
					{
						out += oMatch.text;
						i += 2;
						continue;
					}
					if (n >= '0' && n <= '9')
					{
						var j = i + 1;
						var sNum = '';
						while (j < nLen && j < i + 3 && sTemplate.charAt(j) >= '0' && sTemplate.charAt(j) <= '9')
							sNum += sTemplate.charAt(j++);
						var nIdx = parseInt(sNum, 10);
						if (nIdx >= 1 && nIdx <= 99)
						{
							out += (oMatch.captures[nIdx - 1] || '');
							i = j;
							continue;
						}
						if (nIdx === 0)
						{
							out += oMatch.text;
							i = j;
							continue;
						}
					}
				}
				out += ch2;
				i++;
			}
		}
		else
		{
			out = sTemplate;
		}

		return out;
	}

	/**
	 * @constructor
	 */
	function CAdvancedSearchPattern()
	{
		this.Mode        = SEARCH_MODE_NORMAL;
		this.MatchCase   = false;
		this.PatternText = '';
		this.RegExp      = null;
		this.Error       = null;
	}

	CAdvancedSearchPattern.prototype.Set = function(sPattern, nMode, bMatchCase)
	{
		this.Mode        = nMode || SEARCH_MODE_NORMAL;
		this.MatchCase   = !!bMatchCase;
		this.PatternText = (typeof sPattern === 'string') ? sPattern : '';
		this.RegExp      = null;
		this.Error       = null;

		if (this.Mode === SEARCH_MODE_NORMAL)
			return true;

		if (!this.PatternText.length)
			return true;

		var sSource = null;
		var bUseUnicode = true;
		try
		{
			if (this.Mode === SEARCH_MODE_WILDCARD)
				sSource = WildcardToRegExp(this.PatternText);
			else if (this.Mode === SEARCH_MODE_REGEXP)
				sSource = this.PatternText;
			else
				return true;

			var sFlags = 'g' + (this.MatchCase ? '' : 'i');
			try
			{
				this.RegExp = new RegExp(sSource, sFlags + 'u');
			}
			catch (eUnicode)
			{
				// Some common regex escapes (e.g. "\-") are rejected under the
				// unicode flag; retry without it while keeping PUA tokens intact.
				bUseUnicode = false;
				this.RegExp = new RegExp(sSource, sFlags);
			}
			return true;
		}
		catch (e)
		{
			this.Error = e.message || String(e);
			return false;
		}
	};

	CAdvancedSearchPattern.prototype.IsEmpty = function()
	{
		return !this.RegExp;
	};

	CAdvancedSearchPattern.prototype.HasError = function()
	{
		return !!this.Error;
	};

	CAdvancedSearchPattern.prototype.GetError = function()
	{
		return this.Error;
	};

	CAdvancedSearchPattern.prototype.GetMode = function()
	{
		return this.Mode;
	};

	/**
	 * Find all matches in the virtual text produced from a paragraph stream.
	 * @param {String} sText virtual text (one UTF-16 unit per search element token)
	 * @param {Array} arrIndexMap maps string index -> stream element index
	 * @returns {Array} list of {start, end, text, captures}
	 */
	CAdvancedSearchPattern.prototype.FindAll = function(sText, arrIndexMap)
	{
		if (!this.RegExp || !sText || !arrIndexMap)
			return [];

		var re = new RegExp(this.RegExp.source, this.RegExp.flags);
		re.lastIndex = 0;

		var arrMatches = [];
		var oMatch;
		var nGuard = 0;

		while ((oMatch = re.exec(sText)) !== null && nGuard++ < 10000)
		{
			var nFrom = arrIndexMap[oMatch.index];
			if (undefined === nFrom)
			{
				if (oMatch.index >= sText.length)
					break;
				re.lastIndex++;
				continue;
			}

			var nEndChar = oMatch.index + oMatch[0].length;
			var nTo = nEndChar > oMatch.index ? (arrIndexMap[nEndChar - 1] + 1) : nFrom;

			var arrCaptures = [];
			for (var k = 1; k < oMatch.length; ++k)
				arrCaptures.push(undefined === oMatch[k] ? '' : VirtualToNotation(oMatch[k]));

			var oGroups = null;
			if (oMatch.groups)
			{
				oGroups = {};
				for (var sKey in oMatch.groups)
				{
					if (Object.prototype.hasOwnProperty.call(oMatch.groups, sKey))
						oGroups[sKey] = undefined === oMatch.groups[sKey] ? '' : VirtualToNotation(oMatch.groups[sKey]);
				}
			}

			arrMatches.push({
				start    : nFrom,
				end      : nTo,
				text     : VirtualToNotation(oMatch[0]),
				captures : arrCaptures,
				groups   : oGroups
			});

			if (0 === oMatch[0].length)
				re.lastIndex++;
		}

		return arrMatches;
	};

	CAdvancedSearchPattern.prototype.ExpandReplacement = function(sTemplate, oMatch)
	{
		return ExpandReplacement(sTemplate, oMatch, this.Mode);
	};

	//--------------------------------------------------------export----------------------------------------------------
	window['AscCommonWord'] = window['AscCommonWord'] || {};
	window['AscCommonWord'].CAdvancedSearchPattern      = CAdvancedSearchPattern;
	window['AscCommonWord'].AdvancedSearchMode          = {
		Normal   : SEARCH_MODE_NORMAL,
		Wildcard : SEARCH_MODE_WILDCARD,
		RegExp   : SEARCH_MODE_REGEXP
	};
	window['AscCommonWord'].AdvancedSearchUtils = {
		EscapeRegExp          : EscapeRegExp,
		WildcardToRegExp      : WildcardToRegExp,
		ElementToToken        : ElementToToken,
		ElementToNotation     : ElementToNotation,
		VirtualToNotation     : VirtualToNotation,
		SpecialElementToRegExp: SpecialElementToRegExp,
		ExpandReplacement     : ExpandReplacement
	};

})(window);
