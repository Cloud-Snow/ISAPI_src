using System;
using System.Globalization;

namespace Microsoft.Office.Server.Search.Administration;

internal class IntegerSearchSetting : Microsoft.Office.Server.Search.Administration.SearchSetting
{
	private readonly int minValue;

	private readonly int maxValue;

	internal IntegerSearchSetting(SearchServiceApplication searchApplication, SearchSettingDatabaseType dbType, string paramName, int defaultVal, int minVal, int maxVal)
		: base(searchApplication, dbType, paramName, defaultVal)
	{
		minValue = minVal;
		maxValue = maxVal;
	}

	internal IntegerSearchSetting(SearchServiceApplication searchApplication, SearchSettingId id, int defaultVal, int minVal, int maxVal)
		: this(searchApplication, id.DatabaseTable, id.Name, defaultVal, minVal, maxVal)
	{
	}

	protected override void SetSchemaParameter(object settingValue)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerSchemaParameter(base.SearchApp, base.SettingName, ValidateAndConvertSettingValue(settingValue));
	}

	protected override object GetSchemaParameter()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIntegerSchemaParameter(base.SearchApp, base.SettingName, (int)base.DefaultValue);
	}

	protected override void SetConfigParameter(object settingValue)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(base.SearchApp, base.SettingName, ValidateAndConvertSettingValue(settingValue));
	}

	protected override object GetConfigParameter()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIntegerProperty(base.SearchApp, base.SettingName, (int)base.DefaultValue);
	}

	private int ValidateAndConvertSettingValue(object settingValue)
	{
		if (settingValue == null)
		{
			throw new ArgumentNullException("settingValue");
		}
		int num = Convert.ToInt32(settingValue, CultureInfo.InvariantCulture);
		if (num < minValue || num > maxValue)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSetting_InvalidValueRange), num.ToString(CultureInfo.InvariantCulture), minValue.ToString(CultureInfo.InvariantCulture), maxValue.ToString(CultureInfo.InvariantCulture), base.DisplayName));
		}
		return num;
	}
}
