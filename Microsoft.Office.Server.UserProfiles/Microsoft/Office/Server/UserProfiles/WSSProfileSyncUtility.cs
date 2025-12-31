using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles;

internal class WSSProfileSyncUtility
{
	private static void CreateAlert(string alertTypeId, string alertTitle, string description)
	{
		if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncAlerting) || !ServerApplication.IsSPO)
		{
			return;
		}
		try
		{
			long num = SPOSmartMonitoring.CreateAlert(alertTypeId, alertTitle, description, null, null);
			if (num == -1)
			{
				ULS.SendTraceTag(8183837u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert failed returning -1 [alertType={0} title={1}]", alertTypeId, alertTitle);
			}
			else if (num == -2)
			{
				ULS.SendTraceTag(8183838u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert suppressed the alert, returned -2 [alertType={0} title={1}]", alertTypeId, alertTitle);
			}
			else if (num <= 0)
			{
				ULS.SendTraceTag(8183839u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert returned an unexpected value [alertType={0} title={1} return={2}] exception: {2}", alertTypeId, alertTitle, num);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8183840u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Failed to create an alert [alertType={0} title={1}] exception: {2}", new object[3]
			{
				alertTypeId,
				alertTitle,
				ex.ToString()
			}));
		}
	}

	internal static void RaiseAlertIfDBsOutOfSync(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, List<SPContentDatabase> databasesSorted)
	{
		if (!ServerApplication.IsSPO || databasesSorted == null || databasesSorted.Count <= 0)
		{
			return;
		}
		try
		{
			Microsoft.Office.Server.Administration.UserProfileApplication application = null;
			if (proxy.TryGetUserProfileApplication(out application))
			{
				double maximumAgeInHoursSinceLastWssContentDBSync = application.ConfigPropertyItems.MaximumAgeInHoursSinceLastWssContentDBSync;
				bool flag = false;
				DateTime dateTime = DateTime.UtcNow.AddHours(0.0 - maximumAgeInHoursSinceLastWssContentDBSync);
				if (null != databasesSorted[0] && databasesSorted[0].LastProfileSyncTime < dateTime)
				{
					ULS.SendTraceTag(8183841u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "There are databases that are out of sync that would cause alerting, example [name={0}].", databasesSorted[0].Name);
					flag = true;
				}
				if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncAlerting) || !flag)
				{
					return;
				}
				int num = 0;
				int num2 = 50;
				StringBuilder stringBuilder = new StringBuilder(string.Format(CultureInfo.InvariantCulture, "The following set of databases are out of sync, this will only report the first [{0}] databases: ", new object[1] { num2 }));
				foreach (SPContentDatabase item in databasesSorted)
				{
					DateTime lastProfileSyncTime = item.LastProfileSyncTime;
					if (lastProfileSyncTime < dateTime)
					{
						stringBuilder.Append(item.Name);
						stringBuilder.Append(" ");
						num = checked(num + 1);
						if (num > num2)
						{
							break;
						}
						continue;
					}
					break;
				}
				if (num >= application.ConfigPropertyItems.MinimumContentDBsOutOfSyncThreshold)
				{
					ULS.SendTraceTag(8183842u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder.ToString());
					CreateAlert("WSSSyncFreshness", "One or more content DBs are out of sync", stringBuilder.ToString());
				}
			}
			else
			{
				ULS.SendTraceTag(8183843u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Unable to obtain the UserProfileApplication");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8183872u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "RaiseAlertIfDBsOutOfSync: Exception occured trying to raise an alert, continuing the sync: {0}", new object[1] { ex.ToString() }));
		}
	}

	internal static void GenerateSyncStatistics(List<SPContentDatabase> databaseList)
	{
		try
		{
			List<int> list = new List<int>(databaseList.Count);
			foreach (SPContentDatabase database in databaseList)
			{
				DateTime lastProfileSyncTime = database.LastProfileSyncTime;
				list.Add(checked((int)DateTime.UtcNow.Subtract(lastProfileSyncTime).TotalMinutes));
			}
			list.Sort();
			int count = list.Count;
			string output = string.Format(CultureInfo.InvariantCulture, "WSSSync staleness in minutes for {6} DB's (50%, 75%, 90%, 95%, 99%, Max): [{0}, {1}, {2}, {3}, {4}, {5}]", list[Math.Min(checked(count * 50) / 100, checked(count - 1))], list[Math.Min(checked(count * 75) / 100, checked(count - 1))], list[Math.Min(checked(count * 90) / 100, checked(count - 1))], list[Math.Min(checked(count * 95) / 100, checked(count - 1))], list[Math.Min(checked(count * 99) / 100, checked(count - 1))], list[checked(count - 1)], count);
			ULS.SendTraceTag(8786244u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8786245u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "GenerateSyncStatistics threw an exception: {0}", ex.ToString());
		}
	}
}
