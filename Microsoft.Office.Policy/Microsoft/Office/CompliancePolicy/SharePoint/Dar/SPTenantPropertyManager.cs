using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Dar;

public class SPTenantPropertyManager : IDisposable
{
	private const string TenantPropertyPrefix = "TP";

	private bool isDisposed;

	private string policyCenterUrl = string.Empty;

	public SPTenantPropertyManager(string policyCenterUrl)
	{
		if (string.IsNullOrEmpty(policyCenterUrl))
		{
			throw new ArgumentNullException("policyCenterUrl");
		}
		this.policyCenterUrl = policyCenterUrl;
	}

	public Dictionary<string, string> GetAll()
	{
		return Get("TP");
	}

	public Dictionary<string, string> Get(TenantPropertyGroup propertyGroup)
	{
		return Get(GetKeyPrefix(propertyGroup));
	}

	public static string GetKey(TenantPropertyGroup propertyGroup, string id)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}_{2}", new object[3]
		{
			"TP",
			(int)propertyGroup,
			id
		});
	}

	public static string GetKeyPrefix(TenantPropertyGroup propertyGroup)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}_", new object[2]
		{
			"TP",
			(int)propertyGroup
		});
	}

	public void Save(TenantPropertyGroup tenantPropertyGroup, string id, string value)
	{
		Save(GetKey(tenantPropertyGroup, id), value);
	}

	public void Delete(TenantPropertyGroup tenantPropertyGroup, string id)
	{
		Delete(GetKey(tenantPropertyGroup, id));
	}

	internal void Save(string key, string value)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(policyCenterUrl);
			sPSite.RootWeb.AllowUnsafeUpdates = true;
			if (sPSite.RootWeb.Properties.ContainsKey(key))
			{
				sPSite.RootWeb.Properties[key] = value;
				sPSite.RootWeb.Properties.Update();
			}
			else
			{
				sPSite.RootWeb.Properties.Add(key, value);
				sPSite.RootWeb.Properties.Update();
			}
			sPSite.RootWeb.Update();
			ULS.SendTraceTag(4806433u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Saved Dar Tenant Property Key: {0} Value: {1}", key, value);
		});
	}

	internal void Delete(string key)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(policyCenterUrl);
			if (sPSite.RootWeb.Properties.ContainsKey(key))
			{
				sPSite.RootWeb.AllProperties.Remove(key);
				sPSite.RootWeb.Properties[key] = null;
				sPSite.RootWeb.Update();
				sPSite.RootWeb.Properties.Update();
				ULS.SendTraceTag(4806434u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Deleted Dar Tenant Property Key: {0}", key);
			}
		});
	}

	private Dictionary<string, string> Get(string keyPrefix)
	{
		Dictionary<string, string> properties = new Dictionary<string, string>();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(policyCenterUrl);
			if (sPSite.RootWeb.Properties != null)
			{
				foreach (string key in sPSite.RootWeb.Properties.Keys)
				{
					if (key.StartsWith(keyPrefix, StringComparison.OrdinalIgnoreCase))
					{
						properties.Add(key, sPSite.RootWeb.Properties[key]);
					}
				}
				return;
			}
		});
		return properties;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!isDisposed)
		{
		}
		isDisposed = true;
	}
}
