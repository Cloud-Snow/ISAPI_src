using System;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class SSSAdminBasePage : GlobalAdminPageBase
{
	private string errorMessage = string.Empty;

	private SecureStoreServiceApplicationProxy currentProxy;

	private string serviceAppId;

	private string targetAppId;

	protected static readonly Type stringType = typeof(string);

	protected SecureStoreServiceApplicationProxy CurrentProxy
	{
		get
		{
			if (currentProxy == null)
			{
				errorMessage = string.Empty;
				currentProxy = SSSAdminHelper.GetApplicationProxy(ServiceAppId, out errorMessage);
			}
			return currentProxy;
		}
	}

	protected string DefaultControlName { get; set; }

	protected bool IsPartitioned
	{
		get
		{
			if (CurrentProxy == null)
			{
				throw new InvalidOperationException();
			}
			return SPServiceApplicationProxyUtilities.GetPartitionOptions(CurrentProxy) == SPPartitionOptions.UniquePartitionPerSubscription;
		}
	}

	protected string ServiceAppId
	{
		get
		{
			if (string.IsNullOrEmpty(serviceAppId))
			{
				serviceAppId = Page.Request["AppId"];
				if (string.IsNullOrEmpty(serviceAppId))
				{
					throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_NoServiceApplicationProxyID"));
				}
			}
			return serviceAppId;
		}
	}

	protected string TargetAppId
	{
		get
		{
			if (string.IsNullOrEmpty(targetAppId))
			{
				targetAppId = Page.Request["TargetAppId"];
			}
			return targetAppId;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (CurrentProxy == null)
		{
			throw new SPException(errorMessage);
		}
		LobiServerUtils.RegisterPageDefaultControl(this, GetType(), DefaultControlName);
	}

	public SSSAdminBasePage()
	{
	}
}
