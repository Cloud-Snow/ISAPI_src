using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search;

internal static class DataVerification
{
	private static readonly string IllegalKeywordQueryCharacters = "\"";

	private static string ListBadCharsInString(string s, Predicate<char> isGoodCharacter)
	{
		string text = "";
		for (int i = 0; i < s.Length; i++)
		{
			char c = s[i];
			if (!isGoodCharacter(c) && !text.Contains(c.ToString()))
			{
				text += c;
			}
		}
		return text;
	}

	internal static bool IsValidSearchApplicationName(string name)
	{
		if (name.Length != 36)
		{
			return false;
		}
		return Regex.IsMatch(name, "[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}");
	}

	internal static bool IsValidDatabaseConnectionString(string name)
	{
		string message;
		return IsValidString(name, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeWhitespace, 0, out message);
	}

	internal static bool IsValidGuidString(string name)
	{
		string message;
		return IsValidString(name, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotContainIllegalGuidCharacters, 0, out message);
	}

	internal static bool IsOutOfRange<T>(T value, T min, T max, out string message) where T : IComparable
	{
		object obj = max;
		if (value.CompareTo(obj) <= 0)
		{
			object obj2 = min;
			if (value.CompareTo(obj2) >= 0)
			{
				message = null;
				return false;
			}
		}
		message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.OutOfRangeMessage), new object[2] { min, max });
		return true;
	}

	internal static bool IsValidString(string s, Microsoft.Office.Server.Search.StringRestrictions restrictions, int maxLength, out string message)
	{
		message = null;
		if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && s == null)
		{
			message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage);
			return false;
		}
		if (s != null)
		{
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && s.Length == 0)
			{
				message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmptyMessage);
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && s.Length > maxLength)
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TooLongMessage), new object[1] { maxLength });
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotContainIllegalKeywordQueryCharacters) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && s.IndexOfAny(IllegalKeywordQueryCharacters.ToCharArray()) != -1)
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContainsIllegalKeywordQueryCharactersMessage), new object[1] { IllegalKeywordQueryCharacters });
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotBeWhitespace) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && string.IsNullOrEmpty(s.Trim()))
			{
				message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContainsOnlyWhitespaceMessage);
				return false;
			}
			string text;
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustAvoidRestrictedCharacters) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && (text = ListBadCharsInString(s, FriendlyString.IsFriendlyCharacter)).Length > 0)
			{
				message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContainsRestrictedCharacters);
				StringBuilder stringBuilder = new StringBuilder();
				int i = 0;
				for (int length = text.Length; i < length; i++)
				{
					stringBuilder.Append('\'');
					stringBuilder.Append(text[i]);
					stringBuilder.Append('\'');
					if (i < length - 1)
					{
						stringBuilder.Append(", ");
					}
				}
				message = string.Format(CultureInfo.InvariantCulture, message, new object[1] { stringBuilder.ToString() });
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotContainControlCharacters) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && (text = ListBadCharsInString(s, FriendlyString.IsNotControlCharacter)).Length > 0)
			{
				message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContainsRestrictedCharacters);
				int length2 = text.Length;
				StringBuilder stringBuilder2 = new StringBuilder(5 * length2);
				for (int j = 0; j < length2; j++)
				{
					stringBuilder2.Append('\'');
					stringBuilder2.Append(text[j]);
					stringBuilder2.Append('\'');
					if (j < length2 - 1)
					{
						stringBuilder2.Append(", ");
					}
				}
				message = string.Format(CultureInfo.InvariantCulture, message, new object[1] { stringBuilder2 });
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotContainSpaces) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && s.Contains(" "))
			{
				StringBuilder stringBuilder3 = new StringBuilder();
				stringBuilder3.Append("0x20");
				message = string.Format(CultureInfo.InvariantCulture, message, new object[1] { stringBuilder3.ToString() });
				return false;
			}
			if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotContainIllegalGuidCharacters) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions && !Guid.TryParse(s, out var _))
			{
				message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidGuidTypeMessage);
				return false;
			}
		}
		return true;
	}

	internal static void ThrowIfDateNotUTC(DateTime? date, string parameterName)
	{
		if (date.HasValue && date.Value.Kind != DateTimeKind.Utc)
		{
			throw new ArgumentOutOfRangeException(parameterName, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidUTCDateMessage));
		}
	}

	internal static void ThrowIfInvalidString(string s, string parameterName, Microsoft.Office.Server.Search.StringRestrictions restrictions, int maxLength)
	{
		if ((restrictions & Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull) != Microsoft.Office.Server.Search.StringRestrictions.NoRestrictions)
		{
			ThrowIfNull(s, parameterName);
		}
		if (!IsValidString(s, restrictions, maxLength, out var message))
		{
			ULS.SendTraceTag(1684879714u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", message);
			throw new ArgumentOutOfRangeException(parameterName, message);
		}
	}

	internal static void ThrowIfNull(object o, string parameterName)
	{
		if (o == null)
		{
			ULS.SendTraceTag(1684879715u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
			throw new ArgumentNullException(parameterName, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
		}
	}

	internal static void ThrowIfOutOfRange<T>(T value, string parameterName, T min, T max, bool UseWebPartPageUserException = false) where T : IComparable
	{
		if (IsOutOfRange(value, min, max, out var message))
		{
			ULS.SendTraceTag(1684879716u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", message);
			if (UseWebPartPageUserException)
			{
				throw new WebPartPageUserException(message);
			}
			throw new ArgumentOutOfRangeException(parameterName, message);
		}
	}

	internal static void ThrowIfOutOfRange(DateTime value, string parameterName, DateTime min, DateTime max)
	{
		if (value > max || value < min)
		{
			string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.OutOfRangeMessage), new object[2]
			{
				min.ToString(CultureInfo.CurrentCulture),
				max.ToString(CultureInfo.CurrentCulture)
			});
			ULS.SendTraceTag(1684879717u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", text);
			throw new ArgumentOutOfRangeException(parameterName, text);
		}
	}

	internal static void ThrowIfOutOfRange(string value, string parameterName, string message, char[] invalidChars, int minLength, int maxLength)
	{
		if (value == null)
		{
			ULS.SendTraceTag(1684879718u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
			throw new ArgumentNullException(parameterName, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NullMessage));
		}
		if (string.IsNullOrEmpty(value) || value.Length < minLength || value.Length > maxLength || value.Split(invalidChars).Length > 1)
		{
			ULS.SendTraceTag(1684879719u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "String parameter {0} out of range: {1}", value, message);
			throw new ArgumentOutOfRangeException(parameterName, message);
		}
	}

	internal static void ThrowIfReadOnly(bool isReadOnly, string objectName)
	{
		if (isReadOnly)
		{
			ULS.SendTraceTag(627201u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ReadOnlyObjectMessage));
			throw new NotSupportedException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ReadOnlyObjectMessage), objectName));
		}
	}
}
