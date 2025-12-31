using System;
using System.Collections.Generic;
using System.Globalization;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Supports an array of tags one level deep (no tags within tags). </summary>
public class SimpleTemplateFormat
{
	/// <summary>Specifies the string value that opens a tag ({).</summary>
	public const char TemplateTagBegin = '{';

	/// <summary>Specifies the string value that closes a tag (}).</summary>
	public const char TemplateTagEnd = '}';

	/// <summary>Gets or sets the literal string value stored inside a correctly formatted tag.</summary>
	public string Literal { get; set; }

	/// <summary>Gets or sets a string value representing a correctly formatted tag.</summary>
	public string Tag { get; set; }

	/// <summary>Static method that parses out and stores the tags and literal strings inside a formatted string.</summary>
	/// <param name="format">The string value to be parsed.</param>
	public static List<SimpleTemplateFormat> SimpleParse(string format)
	{
		List<SimpleTemplateFormat> list = new List<SimpleTemplateFormat>();
		int num = 0;
		int length = format.Length;
		int num2 = -1;
		int num3 = -1;
		if (string.IsNullOrEmpty(format))
		{
			throw new ArgumentNullException("format");
		}
		checked
		{
			while (num < length)
			{
				num2 = format.IndexOf('{', num);
				if (num2 == -1)
				{
					char[] array = new char[length - num + 1];
					format.CopyTo(num, array, 0, length - num);
					SimpleTemplateFormat simpleTemplateFormat = new SimpleTemplateFormat();
					simpleTemplateFormat.Literal = new string(array, 0, length - num);
					simpleTemplateFormat.Tag = null;
					list.Add(simpleTemplateFormat);
					break;
				}
				num3 = format.IndexOf('}', num2 + 1);
				if (num3 == -1)
				{
					throw new InvalidTemplateException("missing " + '}' + " for " + '{' + " at position " + num2.ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				if (num2 > num)
				{
					char[] array2 = new char[num2 - num + 1];
					format.CopyTo(num, array2, 0, num2 - num);
					SimpleTemplateFormat simpleTemplateFormat2 = new SimpleTemplateFormat();
					simpleTemplateFormat2.Literal = new string(array2, 0, num2 - num);
					simpleTemplateFormat2.Tag = null;
					list.Add(simpleTemplateFormat2);
				}
				if (num3 > num2 + 1)
				{
					char[] array3 = new char[num3 - num2];
					format.CopyTo(num2 + 1, array3, 0, num3 - num2 - 1);
					SimpleTemplateFormat simpleTemplateFormat3 = new SimpleTemplateFormat();
					simpleTemplateFormat3.Literal = null;
					simpleTemplateFormat3.Tag = new string(array3, 0, num3 - num2 - 1);
					list.Add(simpleTemplateFormat3);
				}
				num = num3 + 1;
			}
			return list;
		}
	}

	/// <summary>Creates an instance of a SimpleTemplateFormat object.</summary>
	public SimpleTemplateFormat()
	{
	}
}
