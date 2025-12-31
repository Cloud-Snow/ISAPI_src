using System;
using System.Collections.Generic;
using System.Data;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("64C24186-B0CD-415d-905C-D5B7118CBD01")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WSSSyncUsageDefinition : SPUsageProvider
{
	public enum SyncType
	{
		Full,
		Sweep
	}

	private const string ProviderName = "WSSSync";

	private List<SPColumnDefinition> m_Columns;

	public override string TableName => "WSSSync";

	public override IList<SPColumnDefinition> Columns
	{
		get
		{
			if (m_Columns == null)
			{
				List<SPColumnDefinition> list = new List<SPColumnDefinition>();
				list.Add(new SPColumnDefinition("ImportStartTime", SqlDbType.DateTime));
				list.Add(new SPColumnDefinition("ImportEndTime", SqlDbType.DateTime));
				list.Add(new SPColumnDefinition("SyncType", SqlDbType.SmallInt));
				list.Add(new SPColumnDefinition("ServerName", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("DatabaseName", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message1", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message2", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message3", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message4", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message5", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message6", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message7", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("Message8", SqlDbType.NVarChar, SPUsageDefinition.TableColumnsMaxSize));
				list.Add(new SPColumnDefinition("NumTenants", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumModifiedProfiles", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumSitesProcessed", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumSitesSkipped", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumSitesNeedFullSync", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumUsersProcessed", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumUsersFailed", SqlDbType.BigInt));
				list.Add(new SPColumnDefinition("NumSitesFailed", SqlDbType.BigInt));
				m_Columns = list;
			}
			return m_Columns;
		}
	}

	public override Type UsageEntryType => typeof(WSSSyncUsageEntry);

	public override string Description => StringResourceManager.GetString("Usage_WSSSync_Desc");

	public static WSSSyncUsageDefinition Local => SPUsageDefinition.GetLocal<WSSSyncUsageDefinition>();

	public WSSSyncUsageDefinition()
	{
	}

	public WSSSyncUsageDefinition(SPFarm farm)
		: base(farm)
	{
	}

	public override SPUsageEntry ParseLogFileEntry(object[] value)
	{
		return new WSSSyncUsageEntry(value);
	}

	public static void RegisterUsageDefinition()
	{
		try
		{
			WSSSyncUsageDefinition local = Local;
			if (local != null && !local.Enabled)
			{
				local.Enabled = true;
				local.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2146757u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unable to register WSSSyncUsageDefinition: {0}", ex.ToString());
		}
	}
}
