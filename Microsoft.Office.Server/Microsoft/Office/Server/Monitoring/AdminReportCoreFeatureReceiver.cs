using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Monitoring;

internal class AdminReportCoreFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1714761845u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Activated.");
		CustomizeAdminReportLibView(properties);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1714761846u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Upgrading.");
		if (upgradeActionName.Equals("B2BUpgrade"))
		{
			CustomizeAdminReportLibView(properties);
		}
	}

	private static void ConfirmNotNull(object value, string parameterName)
	{
		if (value == null)
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	private static void CustomizeAdminReportLibView(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1714761847u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Update default view.");
		ConfirmNotNull(properties, "properties");
		ConfirmNotNull(properties.Feature, "properties.Feature");
		ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		ULS.SendTraceTag(1714761848u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Found Site.");
		SPWeb rootWeb = sPSite.RootWeb;
		if (rootWeb == null)
		{
			return;
		}
		ULS.SendTraceTag(1714761849u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Found Web.");
		SPList list = rootWeb.GetList("AdminReports");
		if (list == null)
		{
			return;
		}
		ULS.SendTraceTag(1714761850u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Found AdminReports list.");
		SPFieldCollection fields = list.Fields;
		SPField sPField = fields.TryGetFieldByStaticName("Title");
		if (sPField == null)
		{
			return;
		}
		ULS.SendTraceTag(1714762032u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Found Title field.");
		checked
		{
			for (int i = 0; i < list.Views.Count; i++)
			{
				SPView sPView = list.Views[i];
				if (sPView.ViewFields.Exists("Title"))
				{
					continue;
				}
				for (int j = 0; j < sPView.ViewFields.Count; j++)
				{
					string text = sPView.ViewFields[j];
					if (text.StartsWith("LinkFilename", StringComparison.OrdinalIgnoreCase))
					{
						ULS.SendTraceTag(1714762033u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AdminReportCore: Found LinkFilename field in a view.");
						sPView.ViewFields.Add(sPField);
						sPView.ViewFields.MoveFieldTo("Title", j + 1);
						sPView.Update();
						break;
					}
				}
			}
		}
	}
}
