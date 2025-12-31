using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SharedWithMeViewListItem : SharedWithMeViewListObject, IComparable
{
	private class SortByDateTimeComparer : IComparer<SharedWithMeViewListItem>
	{
		private string _fieldName = string.Empty;

		private bool _isAscending = true;

		public SortByDateTimeComparer(string fieldName, bool isAscending)
		{
			_fieldName = fieldName;
			_isAscending = isAscending;
		}

		public int Compare(SharedWithMeViewListItem item1, SharedWithMeViewListItem item2)
		{
			string value = item1.GetValue(_fieldName);
			string value2 = item2.GetValue(_fieldName);
			if (!string.IsNullOrWhiteSpace(value) && !string.IsNullOrWhiteSpace(value2))
			{
				DateTime dateTime = Convert.ToDateTime(value, CultureInfo.CurrentCulture);
				DateTime dateTime2 = Convert.ToDateTime(value2, CultureInfo.CurrentCulture);
				if (!_isAscending)
				{
					return DateTime.Compare(dateTime2, dateTime);
				}
				return DateTime.Compare(dateTime, dateTime2);
			}
			throw new InvalidOperationException("SortByDateTimeComparer: Can not sort list due to null or empty field value for field:\"" + _fieldName + "\"");
		}
	}

	private class SortByStringComparer : IComparer<SharedWithMeViewListItem>
	{
		private string _fieldName = string.Empty;

		private bool _isAscending = true;

		public SortByStringComparer(string fieldName, bool isAscending)
		{
			_fieldName = fieldName;
			_isAscending = isAscending;
		}

		public int Compare(SharedWithMeViewListItem item1, SharedWithMeViewListItem item2)
		{
			string value = item1.GetValue(_fieldName);
			string value2 = item2.GetValue(_fieldName);
			if (value != null && value2 != null)
			{
				if (!_isAscending)
				{
					return string.Compare(value2, value, StringComparison.CurrentCulture);
				}
				return string.Compare(value, value2, StringComparison.CurrentCulture);
			}
			throw new InvalidOperationException("SortByStringComparer: Can not sort list due to null value for field:\"" + _fieldName + "\"");
		}
	}

	private class SortByUserNameComparer : IComparer<SharedWithMeViewListItem>
	{
		private string _fieldName = string.Empty;

		private bool _isAscending = true;

		public SortByUserNameComparer(string fieldName, bool isAscending)
		{
			_fieldName = fieldName;
			_isAscending = isAscending;
		}

		public int Compare(SharedWithMeViewListItem item1, SharedWithMeViewListItem item2)
		{
			SharedWithMeViewListObject[] arrayValue = item1.GetArrayValue(_fieldName);
			SharedWithMeViewListObject[] arrayValue2 = item2.GetArrayValue(_fieldName);
			if (arrayValue != null && arrayValue2 != null && arrayValue.Length > 0 && arrayValue2.Length > 0)
			{
				SharedWithMeViewListObject sharedWithMeViewListObject = arrayValue[0];
				SharedWithMeViewListObject sharedWithMeViewListObject2 = arrayValue2[0];
				if (sharedWithMeViewListObject != null && sharedWithMeViewListObject2 != null)
				{
					string value = sharedWithMeViewListObject.GetValue("title");
					string value2 = sharedWithMeViewListObject2.GetValue("title");
					if (!string.IsNullOrWhiteSpace(value) && !string.IsNullOrWhiteSpace(value2))
					{
						if (!_isAscending)
						{
							return string.Compare(value2, value, StringComparison.CurrentCulture);
						}
						return string.Compare(value, value2, StringComparison.CurrentCulture);
					}
				}
			}
			throw new InvalidOperationException("SortByUserNameComparer: Can not sort list due to null or empty field value for field:\"" + _fieldName + "\"");
		}
	}

	public static IComparer<SharedWithMeViewListItem> SortByModifiedDateAscending => new SortByDateTimeComparer("Modified", isAscending: true);

	public static IComparer<SharedWithMeViewListItem> SortByModifiedDateDescending => new SortByDateTimeComparer("Modified", isAscending: false);

	public static IComparer<SharedWithMeViewListItem> SortByTitleAscending => new SortByStringComparer("Title", isAscending: true);

	public static IComparer<SharedWithMeViewListItem> SortByTitleDescending => new SortByStringComparer("Title", isAscending: false);

	public static IComparer<SharedWithMeViewListItem> SortByFileExtensionAscending => new SortByStringComparer("File_x0020_Type", isAscending: true);

	public static IComparer<SharedWithMeViewListItem> SortByFileExtensionDescending => new SortByStringComparer("File_x0020_Type", isAscending: false);

	public static IComparer<SharedWithMeViewListItem> SortByModifiedByAscending => new SortByUserNameComparer("Editor", isAscending: true);

	public static IComparer<SharedWithMeViewListItem> SortByModifiedByDescending => new SortByUserNameComparer("Editor", isAscending: false);

	int IComparable.CompareTo(object obj)
	{
		SharedWithMeViewListObject sharedWithMeViewListObject = (SharedWithMeViewListObject)obj;
		return string.Compare(GetValue("Title"), sharedWithMeViewListObject.GetValue("Title"), StringComparison.OrdinalIgnoreCase);
	}
}
