using System;
using System.Globalization;

namespace Microsoft.Office.Server.Search.Administration;

internal class BooleanSearchSetting : Microsoft.Office.Server.Search.Administration.SearchSetting
{
	internal BooleanSearchSetting(SearchServiceApplication searchApplication, SearchSettingDatabaseType dbType, string paramName, bool defaultVal)
		: base(searchApplication, dbType, paramName, defaultVal)
	{
	}

	internal BooleanSearchSetting(SearchServiceApplication searchApplication, SearchSettingId id, bool defaultVal)
		: base(searchApplication, id, defaultVal)
	{
	}

	protected override void SetSchemaParameter(object settingValue)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolSchemaParameter(base.SearchApp, base.SettingName, ValidateAndConvertSettingValue(settingValue));
	}

	protected override object GetSchemaParameter()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetBoolSchemaParameter(base.SearchApp, base.SettingName, (bool)base.DefaultValue);
	}

	protected override void SetConfigParameter(object settingValue)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(base.SearchApp, base.SettingName, ValidateAndConvertSettingValue(settingValue));
	}

	protected override object GetConfigParameter()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetBoolProperty(base.SearchApp, base.SettingName, (bool)base.DefaultValue);
	}

	private static bool ValidateAndConvertSettingValue(object settingValue)
	{
		if (settingValue == null)
		{
			throw new ArgumentNullException("settingValue");
		}
		return Convert.ToBoolean(settingValue, CultureInfo.InvariantCulture);
	}
}
