using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("7CE1F687-34F4-4C3E-BB06-0127B3A56342")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPFilteredSitesJobDefinition : SPContentDatabaseJobDefinition
{
	protected abstract Guid FeatureId { get; }

	protected SPFilteredSitesJobDefinition()
	{
	}

	protected SPFilteredSitesJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentException("contentDatabase");
		}
		if (jobState == null)
		{
			throw new ArgumentException("jobState");
		}
		SPFeatureQueryResultCollection sPFeatureQueryResultCollection = QueryFeatures(contentDatabase);
		foreach (SPFeature item in sPFeatureQueryResultCollection)
		{
			ULS.ShipAssertTag(4761299u, ULSCat.msoulscat_WSS_Timer, item != null);
			if (item != null)
			{
				try
				{
					using (new SPMonitoredScope($"{base.Name} Job: Processing {item.ParentName}"))
					{
						ULS.ShipAssertTag(4761300u, ULSCat.msoulscat_WSS_Timer, item.Scope == SPFeatureScope.Site || item.Scope == SPFeatureScope.Web);
						ULS.ShipAssertTag(4761301u, ULSCat.msoulscat_WSS_Timer, item.Parent != null);
						switch (item.Scope)
						{
						case SPFeatureScope.Site:
							ProcessSite((SPSite)item.Parent, jobState);
							break;
						case SPFeatureScope.Web:
							ProcessWeb((SPWeb)item.Parent, jobState);
							break;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4761302u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Unexpected, "{0} Job: Error while processing {1}. {2}", base.Name, item.ParentName, ex.ToString());
				}
			}
			if (jobState.ShouldStop)
			{
				break;
			}
		}
	}

	protected virtual SPFeatureQueryResultCollection QueryFeatures(SPContentDatabase contentDatabase)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentException("contentDatabase");
		}
		return contentDatabase.QueryFeatures(FeatureId);
	}

	public virtual void ProcessSite(SPSite site, SPJobState jobState)
	{
		throw new NotImplementedException();
	}

	public virtual void ProcessWeb(SPWeb web, SPJobState jobState)
	{
		throw new NotImplementedException();
	}
}
