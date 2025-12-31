using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles;

internal class MembershipGlobal
{
	internal const string SP_UpdateGroup = "membership_updateGroup";

	internal const string SP_GetGroupById = "membership_getGroupById";

	internal const string SP_GetGroupBySourceAndSourceReference = "membership_getGroupBySourceAndSourceReference";

	internal const string SP_GetGroupCount = "membership_getGroupCount";

	internal const string SP_GetGroupMemberships = "membership_getGroupMemberships";

	internal const string SP_GetGroupImmediateMemberships = "membership_getGroupImmediateMemberships";

	internal const string SP_GetGroupMembers = "ImportExport_GetGroupMembers";

	internal const string SP_EnumerateGroups = "membership_enumerateGroups";

	internal const string SP_DeleteGroup = "membership_deleteGroup";

	internal const string SP_GetMembershipsPaged = "membership_getGroupMembershipsPaged";

	internal const string SP_GetRelatedGroups = "membership_getRelatedGroups";

	internal const string Default_MailNickName = "(null)";

	internal const string Default_Url = "mailto:";

	internal const int MaxLength_DisplayName = 250;

	internal const int MaxLength_MailNickName = 250;

	internal const int MaxLength_Description = 1500;

	internal const int MaxLength_Url = 2048;

	internal const int MaxLength_SourceReference = 2048;

	internal const int MaxLength_NTName = 400;

	internal const int MaxLength_DataSource = 400;

	internal static void ValidateArgument(string argument, string val)
	{
		if (val == null)
		{
			throw new ArgumentNullException(argument);
		}
		if (val.Length == 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_MemberGlobal_cs0"), "argument");
		}
	}

	internal static string ValidatedString(string input, int maxLength, bool isRequired)
	{
		if (input == null)
		{
			input = string.Empty;
		}
		input = input.Trim();
		if (input.Length == 0 && isRequired)
		{
			throw new MembershipRequiredValueException(StringResourceManager.GetString("Exception_MemberGlobal_cs1"));
		}
		if (input.Length > maxLength)
		{
			throw new MembershipInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_MemberGlobal_cs2"), new object[1] { maxLength }));
		}
		return input;
	}

	internal static void ValidateCanPersonalize(UserProfile userProfile)
	{
		if (!userProfile.CanPersonalize)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGlobal_cs3"));
		}
	}

	internal static void ValidateIsSelfOrAdmin(UserProfile userProfile)
	{
		if (!userProfile.IsSelf && !userProfile.ProfileManager.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGlobal_cs4"));
		}
	}

	internal static void ValidateIsAdmin(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (!ProfileManagerBase.CanManagePeople(userProfileApplicationProxy))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGlobal_cs5"));
		}
	}

	internal static void ValidateIsSelfOrAdminForWrite(UserProfile userProfile)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidateAppCanWrite();
		ValidateIsSelfOrAdmin(userProfile);
	}

	internal static void ValidateIsSelfOrAdminForRead(UserProfile userProfile)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidateAppCanRead();
		ValidateIsSelfOrAdmin(userProfile);
	}

	internal static string GetSafeStringFromImport(Hashtable properties, string propName, string defaultValue)
	{
		object obj = SafeGetValueFromImport(properties, propName);
		if (obj == null)
		{
			return defaultValue;
		}
		return obj.ToString();
	}

	internal static long GetSafeInt64FromImport(Hashtable properties, string propName, long defaultValue)
	{
		object obj = SafeGetValueFromImport(properties, propName);
		if (obj == null)
		{
			return defaultValue;
		}
		try
		{
			return Convert.ToInt64(obj, CultureInfo.InvariantCulture);
		}
		catch
		{
			ULS.SendTraceTag(1664641144u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unable to convert {0} to Int64 from import.", obj);
			return defaultValue;
		}
	}

	internal static byte[] GetSafeBinaryFromImport(Hashtable properties, string propName, byte[] defaultValue)
	{
		object obj = SafeGetValueFromImport(properties, propName);
		if (obj == null)
		{
			return defaultValue;
		}
		try
		{
			return (byte[])obj;
		}
		catch
		{
			ULS.SendTraceTag(1664641145u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unable to convert {0} to byte[] from import.", obj);
			return defaultValue;
		}
	}

	internal static object SafeGetValueFromImport(Hashtable properties, string propName)
	{
		if (!properties.ContainsKey(propName))
		{
			return null;
		}
		if (!(properties[propName] is IList<object> { Count: not 0 } list))
		{
			return null;
		}
		return list[0];
	}

	private static void DecodeUTF8(StringBuilder sb, MemoryStream ms)
	{
		if (ms == null || ms.Position == 0)
		{
			return;
		}
		string text = Encoding.UTF8.GetString(ms.GetBuffer(), 0, checked((int)ms.Position));
		ms.Position = 0L;
		string text2 = text;
		foreach (char c in text2)
		{
			if (char.IsControl(c))
			{
				sb.Append(' ');
			}
			else
			{
				sb.Append(c);
			}
		}
	}

	internal static string GetDisplayNameFromSourceReference(string sourceReference)
	{
		checked
		{
			string text;
			if (string.IsNullOrEmpty(sourceReference) || !sourceReference.StartsWith("CN=", StringComparison.OrdinalIgnoreCase))
			{
				text = null;
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder(100);
				MemoryStream memoryStream = null;
				byte b = 0;
				byte b2 = 0;
				for (int i = 3; i < sourceReference.Length; i++)
				{
					char c = sourceReference[i];
					if (b > 0)
					{
						if (('0' <= c && c <= '9') || ('a' <= c && c <= 'f') || ('A' <= c && c <= 'F'))
						{
							byte b3 = ((c <= '9') ? ((byte)(c - 48)) : ((c > 'F') ? ((byte)(c - 97 + 10)) : ((byte)(c - 65 + 10))));
							if (b == 2)
							{
								b2 += b3;
								if (memoryStream == null)
								{
									memoryStream = new MemoryStream();
								}
								memoryStream.WriteByte(b2);
								b = 0;
							}
							else
							{
								b2 = (byte)(b3 * 16);
								b = 2;
							}
							continue;
						}
						if (b == 2)
						{
							if (memoryStream == null)
							{
								memoryStream = new MemoryStream();
							}
							memoryStream.WriteByte(b2);
						}
						DecodeUTF8(stringBuilder, memoryStream);
						stringBuilder.Append(c);
						b = 0;
						continue;
					}
					switch (c)
					{
					default:
						DecodeUTF8(stringBuilder, memoryStream);
						stringBuilder.Append(c);
						continue;
					case '\\':
						b = 1;
						continue;
					case ',':
						break;
					}
					break;
				}
				DecodeUTF8(stringBuilder, memoryStream);
				text = stringBuilder.ToString().Trim();
			}
			if (string.IsNullOrEmpty(text))
			{
				text = StringResourceManager.GetString("MemberGroupUnknownText");
			}
			return text;
		}
	}

	internal static string GetUrlFromMail(string mail)
	{
		if (string.IsNullOrEmpty(mail) || string.CompareOrdinal(mail, "(null)") == 0)
		{
			return "mailto:";
		}
		return "mailto:" + mail;
	}
}
