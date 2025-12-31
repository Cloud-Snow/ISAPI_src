using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

internal class SchemaMethods
{
	public static ManagedType GetManagedType(int Type)
	{
		bool flag = false;
		foreach (ManagedType value in Enum.GetValues(typeof(ManagedType)))
		{
			if (Type.Equals((int)value))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new AdminException(ErrorCodeRes.InvalidManagedTypeValueError, Type.ToString());
		}
		return (ManagedType)Type;
	}

	public static ManagedPropertySortableType GetManagedPropertySortableType(int SortableType)
	{
		bool flag = false;
		foreach (ManagedPropertySortableType value in Enum.GetValues(typeof(ManagedPropertySortableType)))
		{
			if (SortableType.Equals((int)value))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new AdminException(ErrorCodeRes.InvalidManagedPropertySortableTypeError, SortableType.ToString());
		}
		return (ManagedPropertySortableType)SortableType;
	}

	public static SummaryType GetManagedPropertySummaryType(int ManagedPropertySummaryType)
	{
		bool flag = false;
		foreach (SummaryType value in Enum.GetValues(typeof(SummaryType)))
		{
			if (ManagedPropertySummaryType.Equals((int)value))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new AdminException(ErrorCodeRes.InvalidManagedPropertySummaryTypeError, ManagedPropertySummaryType.ToString());
		}
		return (SummaryType)ManagedPropertySummaryType;
	}

	public static DateTimeResolutionType GetDateTimeResolutionType(int Type)
	{
		bool flag = false;
		foreach (DateTimeResolutionType value in Enum.GetValues(typeof(DateTimeResolutionType)))
		{
			if (Type.Equals((int)value))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new AdminException(ErrorCodeRes.InvalidDateTimeResolutionTypeValueError, Type.ToString());
		}
		return (DateTimeResolutionType)Type;
	}
}
