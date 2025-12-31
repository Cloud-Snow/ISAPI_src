using System;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Preservation;

public class HoldInfo
{
	private const char HOLD_INFO_DELIMITER = ',';

	private const string DATE_TIME_FORMAT = "MM/dd/yyyy H:mm:ss";

	private const string INT_FORMAT = "";

	internal static readonly Guid POLICY_BASED_HOLD_CASE_ID = new Guid("724b2f80-24e9-4af4-8f23-5257771617be");

	private Guid holdId;

	private Guid caseId;

	private string url;

	private string query;

	private CultureInfo culture;

	private DateTime holdAddedDate;

	private DateTime holdUpdatedDate;

	private int itemHoldPeriod;

	private HoldPeriodType itemHoldPeriodType;

	private HoldPeriodSourceColumn itemHoldPeriodSourceType;

	private DiscoveryActionType action;

	private HoldOrigin origin;

	public Guid HoldId
	{
		get
		{
			return holdId;
		}
		internal set
		{
			holdId = value;
		}
	}

	public Guid CaseId
	{
		get
		{
			return caseId;
		}
		internal set
		{
			caseId = value;
		}
	}

	public string ServerRelativeUrl
	{
		get
		{
			return url;
		}
		internal set
		{
			url = value;
			if (!string.IsNullOrEmpty(url) && !url.EndsWith("/", StringComparison.Ordinal))
			{
				url += '/';
			}
		}
	}

	public DateTime HoldAddedDate
	{
		get
		{
			return holdAddedDate;
		}
		internal set
		{
			if (!ValidDate(value))
			{
				throw new ArgumentException("value");
			}
			holdAddedDate = value;
		}
	}

	public DateTime HoldUpdatedDate
	{
		get
		{
			return holdUpdatedDate;
		}
		internal set
		{
			if (!ValidDate(value))
			{
				throw new ArgumentException("value");
			}
			holdUpdatedDate = value;
		}
	}

	public string Query
	{
		get
		{
			return query;
		}
		internal set
		{
			query = value;
		}
	}

	public int ItemHoldPeriod
	{
		get
		{
			return itemHoldPeriod;
		}
		internal set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("ItemHoldPeriod");
			}
			itemHoldPeriod = value;
		}
	}

	public HoldPeriodType ItemHoldPeriodType
	{
		get
		{
			return itemHoldPeriodType;
		}
		internal set
		{
			itemHoldPeriodType = value;
		}
	}

	public HoldPeriodSourceColumn ItemHoldPeriodSourceColumn
	{
		get
		{
			return itemHoldPeriodSourceType;
		}
		internal set
		{
			itemHoldPeriodSourceType = value;
		}
	}

	public CultureInfo Culture
	{
		get
		{
			return culture;
		}
		internal set
		{
			culture = value;
		}
	}

	internal DiscoveryActionType Action
	{
		get
		{
			return action;
		}
		set
		{
			action = value;
		}
	}

	internal HoldOrigin Origin
	{
		get
		{
			return origin;
		}
		set
		{
			origin = value;
		}
	}

	public DateTime TimeBasedHoldDate
	{
		get
		{
			if (itemHoldPeriod > 0)
			{
				DateTime result = DateTime.UtcNow;
				switch (ItemHoldPeriodType)
				{
				case HoldPeriodType.Day:
					result = result.AddDays(itemHoldPeriod * -1);
					break;
				case HoldPeriodType.Month:
					result = result.AddMonths(itemHoldPeriod * -1);
					break;
				case HoldPeriodType.Year:
					result = result.AddYears(itemHoldPeriod * -1);
					break;
				}
				return result;
			}
			return DateTime.MaxValue;
		}
	}

	private static bool ValidDate(DateTime value)
	{
		if (value.Kind != DateTimeKind.Utc)
		{
			return value == DateTime.MinValue;
		}
		return true;
	}

	internal static DateTime ParseDate(string value)
	{
		return DateTime.ParseExact(value, "MM/dd/yyyy H:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal);
	}

	internal static int ParseInt(string integer)
	{
		if (!int.TryParse(integer, out var result))
		{
			result = 0;
			ULS.SendTraceTag(3543199u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to parse int", integer);
		}
		return result;
	}

	internal static string DateAsString(DateTime dt)
	{
		return dt.ToString("MM/dd/yyyy H:mm:ss", CultureInfo.InvariantCulture);
	}

	internal static string IntAsString(int integer)
	{
		return integer.ToString("", CultureInfo.InvariantCulture);
	}

	internal HoldInfo()
	{
		HoldAddedDate = DateTime.UtcNow;
		HoldUpdatedDate = DateTime.MinValue;
		Query = string.Empty;
		ItemHoldPeriod = 0;
		Origin = HoldOrigin.DiscoveryOrTimeBased;
	}

	internal bool IsApplicableHold(string webUrl, DateTime createdDate, DateTime modifiedDate)
	{
		if (!webUrl.EndsWith("/", StringComparison.Ordinal))
		{
			webUrl += '/';
		}
		bool flag = webUrl.Equals(ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) || webUrl.StartsWith(ServerRelativeUrl, StringComparison.OrdinalIgnoreCase);
		if (flag && ItemHoldPeriod > 0)
		{
			switch (ItemHoldPeriodSourceColumn)
			{
			case HoldPeriodSourceColumn.Created:
				flag = createdDate > TimeBasedHoldDate;
				break;
			case HoldPeriodSourceColumn.Modified:
				flag = modifiedDate > TimeBasedHoldDate;
				break;
			}
		}
		return flag;
	}

	internal bool IsHoldInitiatedWeb(string webUrl)
	{
		if (!webUrl.EndsWith("/", StringComparison.Ordinal))
		{
			webUrl += '/';
		}
		return webUrl.Equals(ServerRelativeUrl, StringComparison.OrdinalIgnoreCase);
	}

	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(HoldId.ToString());
		stringBuilder.Append(',');
		stringBuilder.Append(CaseId.ToString());
		stringBuilder.Append(',');
		stringBuilder.Append(DateAsString(HoldAddedDate));
		stringBuilder.Append(',');
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(ServerRelativeUrl));
		stringBuilder.Append(',');
		if (Culture != null)
		{
			stringBuilder.Append(Culture.LCID);
		}
		stringBuilder.Append(',');
		stringBuilder.Append(IntAsString(ItemHoldPeriod));
		stringBuilder.Append(',');
		stringBuilder.Append(ItemHoldPeriodType.ToString());
		stringBuilder.Append(',');
		stringBuilder.Append(ItemHoldPeriodSourceColumn.ToString());
		stringBuilder.Append(',');
		stringBuilder.Append(Origin);
		return stringBuilder.ToString();
	}

	public override bool Equals(object obj)
	{
		if (obj is HoldInfo { HoldId: var guid } holdInfo)
		{
			if (guid.Equals(HoldId))
			{
				return holdInfo.ServerRelativeUrl.Equals(ServerRelativeUrl, StringComparison.OrdinalIgnoreCase);
			}
			return false;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return HoldId.GetHashCode() ^ ServerRelativeUrl.GetHashCode();
	}

	internal static HoldInfo Parse(string property)
	{
		if (string.IsNullOrEmpty(property))
		{
			return null;
		}
		ULS.SendTraceTag(4773569u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Parsing a HoldInfo instance from a property string.  Property string: ", property);
		string[] array = property.Split(',');
		HoldInfo holdInfo = new HoldInfo();
		try
		{
			holdInfo.HoldId = new Guid(array[0]);
			holdInfo.CaseId = new Guid(array[1]);
			holdInfo.HoldAddedDate = ParseDate(array[2]);
			holdInfo.ServerRelativeUrl = (string.IsNullOrEmpty(array[3]) ? string.Empty : SPHttpUtility.UrlKeyValueDecode(array[3]));
			holdInfo.ItemHoldPeriod = 0;
			if (array.Length > 4 && !string.IsNullOrEmpty(array[4]))
			{
				holdInfo.Culture = new CultureInfo(int.Parse(array[4], CultureInfo.InvariantCulture));
				if (array.Length > 7 && !string.IsNullOrEmpty(array[5]) && !string.IsNullOrEmpty(array[6]) && !string.IsNullOrEmpty(array[7]))
				{
					holdInfo.ItemHoldPeriod = ParseInt(array[5]);
					if (!Enum.TryParse<HoldPeriodType>(array[6], out var result))
					{
						ULS.SendTraceTag(3543200u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to parse string \"{0}\" for ItemHoldPeriod while creating new HoldInfo object", array[6]);
						result = HoldPeriodType.Day;
					}
					holdInfo.ItemHoldPeriodType = result;
					if (!Enum.TryParse<HoldPeriodSourceColumn>(array[7], out var result2))
					{
						ULS.SendTraceTag(3543201u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to parse string \"{0}\" for ItemHoldPeriodSourceColumn while creating new HoldInfo object", array[7]);
						result2 = HoldPeriodSourceColumn.Created;
					}
					holdInfo.ItemHoldPeriodSourceColumn = result2;
				}
			}
			if (array.Length > 8 && !string.IsNullOrEmpty(array[8]))
			{
				if (Enum.TryParse<HoldOrigin>(array[8], out var result3))
				{
					holdInfo.Origin = result3;
				}
				else
				{
					ULS.SendTraceTag(4773570u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "The HoldInfo has a ninth token, but it is not a known value of the HoldOrigin enumeration.  Token: {0}", result3);
					holdInfo.Origin = HoldOrigin.DiscoveryOrTimeBased;
				}
			}
			else
			{
				holdInfo.Origin = HoldOrigin.DiscoveryOrTimeBased;
			}
		}
		catch
		{
			ULS.SendTraceTag(525389u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to parse string \"{0}\"to create new HoldInfo object", property);
			throw;
		}
		return holdInfo;
	}
}
