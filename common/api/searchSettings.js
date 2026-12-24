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
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	/**
	 * @constructor
	 */
	function CSearchSettings()
	{
		this.Text       = "";
		this.MatchCase  = false;
		this.Word       = false;
		this.SearchMode = 0; // 0 - plain, 1 - Word wildcards, 2 - regular expression
	}
	CSearchSettings.prototype.GetText = function()
	{
		return this.Text;
	};
	CSearchSettings.prototype.SetText = function(sValue)
	{
		this.Text = sValue;
	};
	CSearchSettings.prototype.GetSearchMode = function()
	{
		return this.SearchMode || 0;
	};
	CSearchSettings.prototype.SetSearchMode = function(nMode)
	{
		this.SearchMode = nMode || 0;
	};
	CSearchSettings.prototype.SetMatchCase = function(isMatchCase)
	{
		this.MatchCase = isMatchCase;
	};
	CSearchSettings.prototype.IsMatchCase = function()
	{
		return this.MatchCase;
	};
	CSearchSettings.prototype.SetWholeWords = function(isWholeWords)
	{
		this.Word = isWholeWords;
	};
	CSearchSettings.prototype.IsWholeWords = function()
	{
		return this.Word;
	};
	//--------------------------------------------------------export----------------------------------------------------
	window['AscCommon'] = window['AscCommon'] || {};
	window['AscCommon'].CSearchSettings    = CSearchSettings;
	window['AscCommon']["CSearchSettings"] = CSearchSettings;

	CSearchSettings.prototype['get_Text']        = CSearchSettings.prototype.get_Text        = CSearchSettings.prototype.GetText;
	CSearchSettings.prototype['put_Text']        = CSearchSettings.prototype.put_Text        = CSearchSettings.prototype.SetText;
	CSearchSettings.prototype['get_MatchCase']   = CSearchSettings.prototype.get_MatchCase   = CSearchSettings.prototype.IsMatchCase;
	CSearchSettings.prototype['put_MatchCase']   = CSearchSettings.prototype.put_MatchCase   = CSearchSettings.prototype.SetMatchCase;
	CSearchSettings.prototype['get_WholeWords']  = CSearchSettings.prototype.get_WholeWords  = CSearchSettings.prototype.IsWholeWords;
	CSearchSettings.prototype['put_WholeWords']  = CSearchSettings.prototype.put_WholeWords  = CSearchSettings.prototype.SetWholeWords;
	CSearchSettings.prototype['get_SearchMode']  = CSearchSettings.prototype.get_SearchMode  = CSearchSettings.prototype.GetSearchMode;
	CSearchSettings.prototype['put_SearchMode']  = CSearchSettings.prototype.put_SearchMode  = CSearchSettings.prototype.SetSearchMode;

})(window);
