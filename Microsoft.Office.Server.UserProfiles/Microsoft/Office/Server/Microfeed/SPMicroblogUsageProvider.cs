using System;
using System.Collections.Generic;
using System.Data;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Microfeed;

[Guid("BE07220B-CF5D-4BBC-9B83-2BD9B1DB0670")]
internal class SPMicroblogUsageProvider : SPUsageProvider
{
	internal const string MicroblogUsageTelemetryTableName = "MicroblogUsageTelemetry";

	internal const int NVarCharSize = 256;

	private static List<SPColumnDefinition> s_columns = InitColumns();

	public override IList<SPColumnDefinition> Columns => s_columns;

	public override string TableName => "MicroblogUsageTelemetry";

	public override bool ProvisionSchema => true;

	public override Type UsageEntryType => typeof(Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry);

	public override bool Hidden => false;

	public override string Description => "Definition of usage fields for microblog telemetry";

	public static Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider Local => SPUsageDefinition.GetLocal<Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider>();

	private static List<SPColumnDefinition> InitColumns()
	{
		List<SPColumnDefinition> list = new List<SPColumnDefinition>();
		for (int i = 0; i < Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TotalCount; i = checked(i + 1))
		{
			Microsoft.Office.Server.Microfeed.SPMicroblogUsageField sPMicroblogUsageField = (Microsoft.Office.Server.Microfeed.SPMicroblogUsageField)i;
			if (sPMicroblogUsageField.Type == SqlDbType.NVarChar)
			{
				list.Add(new SPColumnDefinition(sPMicroblogUsageField.Name, sPMicroblogUsageField.Type, 256));
			}
			else
			{
				list.Add(new SPColumnDefinition(sPMicroblogUsageField.Name, sPMicroblogUsageField.Type));
			}
		}
		return list;
	}

	public SPMicroblogUsageProvider()
	{
	}

	public SPMicroblogUsageProvider(SPFarm farm)
		: base(farm)
	{
	}

	public override SPUsageEntry ParseLogFileEntry(object[] value)
	{
		return new Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry(value);
	}

	public static void RegisterUsageDefinition(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		ULS.SendTraceTag(2130655u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroblogUsageTelemetry RegisterUsageDefinition()");
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider local = SPUsageDefinition.GetLocal<Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider>();
		if (!(null == local) && !local.Enabled)
		{
			local.Enabled = true;
			local.Update();
		}
	}

	public static void UnregisterUsageDefinition(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		ULS.SendTraceTag(2130657u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroblogUsageTelemetry UnregisterUsageDefinition()");
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider local = SPUsageDefinition.GetLocal<Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider>();
		if (null == local)
		{
			ULS.SendTraceTag(2130658u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Could not get the usage definition for microblog telemetry for unregistration");
		}
		else if (local.Enabled)
		{
			local.Enabled = false;
			local.Update();
		}
	}
}
