/*
* Copyright (c). 2020-2026 Daniel Patterson, MCSD (danielanywhere).
* 
* This program is free software: you can redistribute it and/or modify
* it under the terms of the GNU General Public License as published by
* the Free Software Foundation, either version 3 of the License, or
* (at your option) any later version.
* 
* This program is distributed in the hope that it will be useful,
* but WITHOUT ANY WARRANTY; without even the implied warranty of
* MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
* GNU General Public License for more details.
* 
* You should have received a copy of the GNU General Public License
* along with this program.  If not, see <https://www.gnu.org/licenses/>.
* 
*/

using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

using static FileTools.FileToolsUtil;

namespace FileTools
{
	//*-------------------------------------------------------------------------*
	//*	VttEntryCollection																											*
	//*-------------------------------------------------------------------------*
	/// <summary>
	/// Collection of VttEntryItem Items.
	/// </summary>
	public class VttEntryCollection : List<VttEntryItem>
	{
		//*************************************************************************
		//*	Private																																*
		//*************************************************************************
		/// <summary>
		/// The working string builder for the current line.
		/// </summary>
		private StringBuilder mBuilder = new StringBuilder();
		/// <summary>
		/// Reference to the working entry for the current line.
		/// </summary>
		private VttEntryItem mEntry = new VttEntryItem();

		//*************************************************************************
		//*	Protected																															*
		//*************************************************************************
		//*************************************************************************
		//*	Public																																*
		//*************************************************************************
		//*-----------------------------------------------------------------------*
		//*	AddOther																															*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Add an inconsequential string pattern to the end of the current line.
		/// </summary>
		/// <param name="otherPattern">
		/// The pattern to append.
		/// </param>
		public void AddOther(string otherPattern)
		{
			string text = "";

			if(otherPattern?.Length > 0)
			{
				text = Regex.Replace(otherPattern, "[\\!\\#\\$\\%\\&\\<\\>]", ".");
				mBuilder.Append(text);
			}
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	AddParagraph																													*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Add a blank paragraph to the list.
		/// </summary>
		public void AddParagraph()
		{
			if(mBuilder.Length > 0)
			{
				FlushLine();
				mCurrentTime = mEntry.TimeBegin += mPausePerParagraph;
			}
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	AddPunctuation																												*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Add the supplied punctuation to the end of the current line.
		/// </summary>
		/// <param name="punctuation">
		/// The punctuation to add to the current working line.
		/// </param>
		public void AddPunctuation(string punctuation)
		{
			VttEntryItem lastEntry = null;

			if(punctuation?.Length > 0)
			{
				if(mBuilder.Length > 0)
				{
					mBuilder.Append(punctuation);
					if(punctuation.Contains(',') ||
						punctuation.Contains(';') ||
						punctuation.Contains(':'))
					{
						mCurrentTime += mPausePerComma;
					}
					else if(punctuation.Contains('.'))
					{
						mCurrentTime += mPausePerPeriod;
					}
				}
				else if(this.Count > 0)
				{
					lastEntry = this[^1];
					if(mEntry != null)
					{
						mEntry.TimeBegin = lastEntry.TimeEnd;
					}
					lastEntry.Text += punctuation;
					if(punctuation.Contains(',') ||
						punctuation.Contains(';') ||
						punctuation.Contains(':'))
					{
						lastEntry.TimeEnd += mPausePerComma;
						mCurrentTime += mPausePerComma;
					}
					else if(punctuation.Contains('.'))
					{
						lastEntry.TimeEnd += mPausePerPeriod;
						mCurrentTime += mPausePerPeriod;
					}
				}
			}
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	AddWord																																*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Add the specified word to the current entry.
		/// </summary>
		/// <param name="text">
		/// The text to add.
		/// </param>
		/// <remarks>
		/// If the word will fit on the current line, it is posted to the end
		/// of the working line. Otherwise, the previous entry is flushed and
		/// a new one is created.
		/// </remarks>
		public void AddWord(string text)
		{
			char[] chars = null;
			int index = 0;
			List<string> lines = null;
			string localText = "";

			if(text?.Length > 0)
			{
				localText = text.Trim();
				if(localText.Length > mMaxCharactersPerLine)
				{
					//	The supplied text length is longer than an allowable line.
					FlushLine();
					lines = new List<string>();
					chars = localText.ToCharArray();
					foreach(char charItem in chars)
					{
						mBuilder.Append(charItem);
						index++;
						if(index >= mMaxCharactersPerLine)
						{
							mCurrentTime += mTimePerWord;
							FlushLine();
							index = 0;
						}
					}
					if(mBuilder.Length > 0)
					{
						mCurrentTime += mTimePerWord;
					}
				}
				else if(localText.Length + mBuilder.Length > mMaxCharactersPerLine)
				{
					//	The current word needs to be placed on the next line.
					FlushLine();
					mBuilder.Append(localText);
					mCurrentTime += mTimePerWord;
				}
				else
				{
					//	Add the current word to the existing line.
					if(mBuilder.Length > 0)
					{
						mBuilder.Append(' ');
					}
					mBuilder.Append(localText);
					mCurrentTime += mTimePerWord;
				}
			}
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	CurrentTime																														*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for <see cref="CurrentTime">CurrentTime</see>.
		/// </summary>
		private TimeSpan mCurrentTime = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the current tracking time for methods on this collection.
		/// </summary>
		public TimeSpan CurrentTime
		{
			get { return mCurrentTime; }
			set { mCurrentTime = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	FlushLine																															*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Flush the contents of the current line and start another.
		/// </summary>
		public void FlushLine()
		{
			if(mBuilder.Length > 0)
			{
				mEntry.Text = mBuilder.ToString();
				mEntry.TimeEnd = mCurrentTime;
				this.Add(mEntry);
				FileToolsUtil.Clear(mBuilder);
			}
			mEntry = new VttEntryItem();
			mEntry.TimeBegin = mCurrentTime;
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	MaxCharactersPerLine																									*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for
		/// <see cref="MaxCharactersPerLine">MaxCharactersPerLine</see>.
		/// </summary>
		private int mMaxCharactersPerLine = 32;
		/// <summary>
		/// Get/Set the maximum number of characters per line.
		/// </summary>
		public int MaxCharactersPerLine
		{
			get { return mMaxCharactersPerLine; }
			set { mMaxCharactersPerLine = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	PausePerComma																													*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for <see cref="PausePerComma">PausePerComma</see>.
		/// </summary>
		private TimeSpan mPausePerComma = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the amount of time to pause whenever a comma is encountered.
		/// </summary>
		public TimeSpan PausePerComma
		{
			get { return mPausePerComma; }
			set { mPausePerComma = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	PausePerParagraph																											*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for
		/// <see cref="PausePerParagraph">PausePerParagraph</see>.
		/// </summary>
		private TimeSpan mPausePerParagraph = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the amount of time to pause whenever a paragraph break is
		/// encountered.
		/// </summary>
		public TimeSpan PausePerParagraph
		{
			get { return mPausePerParagraph; }
			set { mPausePerParagraph = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	PausePerPeriod																												*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for <see cref="PausePerPeriod">PausePerPeriod</see>.
		/// </summary>
		private TimeSpan mPausePerPeriod = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the amount of time to pause whenever a period is encountered.
		/// </summary>
		public TimeSpan PausePerPeriod
		{
			get { return mPausePerPeriod; }
			set { mPausePerPeriod = value; }
		}
		//*-----------------------------------------------------------------------*

		////*-----------------------------------------------------------------------*
		////*	PostEntry																															*
		////*-----------------------------------------------------------------------*
		///// <summary>
		///// Post a caption entry to the collection.
		///// </summary>
		///// <param name="text">
		///// The text associated with the caption.
		///// </param>
		///// <param name="startTime">
		///// The starting time of the caption.
		///// </param>
		///// <param name="endTime">
		///// The ending time of the caption.
		///// </param>
		//public void PostEntry(string text, TimeSpan startTime, TimeSpan endTime)
		//{
		//	VttEntryItem entry = null;

		//	if(text?.Length > 0)
		//	{
		//		if(endTime > startTime)
		//		{
		//			entry = new VttEntryItem()
		//			{
		//				TimeBegin = startTime,
		//				TimeEnd = endTime,
		//				Text = text
		//			};
		//			this.Add(entry);
		//		}
		//	}
		//}
		////*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	TimePerWord																														*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Private member for <see cref="TimePerWord">TimePerWord</see>.
		/// </summary>
		private TimeSpan mTimePerWord = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the amount of time to pronounce a word at the current tempo.
		/// </summary>
		public TimeSpan TimePerWord
		{
			get { return mTimePerWord; }
			set { mTimePerWord = value; }
		}
		//*-----------------------------------------------------------------------*


	}
	//*-------------------------------------------------------------------------*

	//*-------------------------------------------------------------------------*
	//*	VttEntryItem																														*
	//*-------------------------------------------------------------------------*
	/// <summary>
	/// Individual caption entry within a VTT file.
	/// </summary>
	public class VttEntryItem
	{
		//*************************************************************************
		//*	Private																																*
		//*************************************************************************
		//*************************************************************************
		//*	Protected																															*
		//*************************************************************************
		//*************************************************************************
		//*	Public																																*
		//*************************************************************************
		//*-----------------------------------------------------------------------*
		//*	GroupName																															*
		//*-----------------------------------------------------------------------*
		private string mGroupName = "";
		/// <summary>
		/// Get/Set the name of the group within which this entry is found.
		/// </summary>
		public string GroupName
		{
			get { return mGroupName; }
			set { mGroupName = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	Id																																		*
		//*-----------------------------------------------------------------------*
		private string mId = "";
		/// <summary>
		/// Get/Set the ID of this clip uniqe to this collection.
		/// </summary>
		public string Id
		{
			get { return mId; }
			set { mId = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	RelativeIndex																													*
		//*-----------------------------------------------------------------------*
		private int mRelativeIndex = 0;
		/// <summary>
		/// Get/Set the relative index of this entry within its group.
		/// </summary>
		public int RelativeIndex
		{
			get { return mRelativeIndex; }
			set { mRelativeIndex = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	Text																																	*
		//*-----------------------------------------------------------------------*
		private string mText = "";
		/// <summary>
		/// Get/Set the text content of this entry.
		/// </summary>
		public string Text
		{
			get { return mText; }
			set { mText = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	TimeBegin																															*
		//*-----------------------------------------------------------------------*
		private TimeSpan mTimeBegin = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the beginning time of this clip.
		/// </summary>
		public TimeSpan TimeBegin
		{
			get { return mTimeBegin; }
			set { mTimeBegin = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	TimeEnd																																*
		//*-----------------------------------------------------------------------*
		private TimeSpan mTimeEnd = TimeSpan.Zero;
		/// <summary>
		/// Get/Set the ending time of this clip.
		/// </summary>
		public TimeSpan TimeEnd
		{
			get { return mTimeEnd; }
			set { mTimeEnd = value; }
		}
		//*-----------------------------------------------------------------------*

		//*-----------------------------------------------------------------------*
		//*	ToString																															*
		//*-----------------------------------------------------------------------*
		/// <summary>
		/// Return the string representation of this item.
		/// </summary>
		/// <returns>
		/// The string representation of this item.
		/// </returns>
		public override string ToString()
		{
			StringBuilder builder = new StringBuilder();

			builder.Append($"{mTimeBegin.Hours.ToString().PadLeft(2, '0')}");
			builder.Append('.');
			builder.Append($"{mTimeBegin.Minutes.ToString().PadLeft(2, '0')}");
			builder.Append('.');
			builder.Append($"{mTimeBegin.Seconds.ToString().PadLeft(2, '0')}");
			builder.Append("->");
			builder.Append($"{mTimeEnd.Hours.ToString().PadLeft(2, '0')}");
			builder.Append('.');
			builder.Append($"{mTimeEnd.Minutes.ToString().PadLeft(2, '0')}");
			builder.Append('.');
			builder.Append($"{mTimeEnd.Seconds.ToString().PadLeft(2, '0')}");
			builder.Append(' ');
			builder.Append($"{mText}");
			return builder.ToString();
		}
		//*-----------------------------------------------------------------------*


	}
	//*-------------------------------------------------------------------------*

}
