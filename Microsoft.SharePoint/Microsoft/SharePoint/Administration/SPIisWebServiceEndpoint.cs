using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("B32BD402-DDF1-4332-861E-89E1B9005B06")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIisWebServiceEndpoint : SPPersistedObject, IServiceEndpoint, IBackupRestore
{
	[Persisted]
	private string m_BindingName;

	[Persisted]
	private string m_RelativeAddress;

	[Persisted]
	private string m_HostName;

	private string m_FullPath;

	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	public Uri Uri => new SPLoadBalancedUri(IisWebServiceApplication, base.Name);

	private SPIisWebServiceApplication IisWebServiceApplication => base.Parent as SPIisWebServiceApplication;

	internal SPIisBinding Binding => ServiceSettings.Bindings[m_BindingName];

	private string Path
	{
		get
		{
			if (m_FullPath == null)
			{
				m_FullPath = MakeEndpointPath();
			}
			return m_FullPath;
		}
	}

	private SPIisWebServiceSettings ServiceSettings => IisWebServiceApplication.ServiceSettings;

	public IEnumerable<Uri> ListenUris
	{
		get
		{
			if (!string.IsNullOrEmpty(m_HostName))
			{
				yield return GetEndpointUri(m_HostName);
				yield break;
			}
			foreach (SPIisWebServiceInstance iisWebServiceInstance in IisWebServiceApplication.ServiceInstances)
			{
				if (null != iisWebServiceInstance && iisWebServiceInstance.Status == SPObjectStatus.Online && null != iisWebServiceInstance.Server)
				{
					yield return GetEndpointUri(iisWebServiceInstance.Server.Address);
				}
			}
		}
	}

	public override string TypeName => SPResource.GetString("SSVCBRServiceEndpointTitle");

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.UInt64" />.</returns>
	ulong IBackupRestore.DiskSizeRequired => 0uL;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	bool IBackupRestore.CanRenameOnRestore => false;

	public SPIisWebServiceEndpoint()
	{
	}

	internal SPIisWebServiceEndpoint(string name, SPIisWebServiceApplication serviceApplication, string bindingName, string relativeAddress)
		: base(name, serviceApplication)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (null == serviceApplication)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (string.IsNullOrEmpty(bindingName))
		{
			throw new ArgumentNullException("bindingName");
		}
		if (!string.IsNullOrEmpty(relativeAddress) && ('/' == relativeAddress[0] || relativeAddress.Contains(Uri.SchemeDelimiter)))
		{
			throw new ArgumentOutOfRangeException("relativeAddress");
		}
		m_BindingName = bindingName;
		m_RelativeAddress = relativeAddress;
	}

	/// <param name="hostName"></param>
	public void SetHostName(string hostName)
	{
		m_HostName = hostName;
	}

	public void ResetHostName()
	{
		m_HostName = null;
	}

	/// <returns>Returns <see cref="T:System.Uri" />.</returns>
	/// <param name="serviceInstance"></param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	[Obsolete("This method is obsolete.")]
	public Uri GetEndpointUri(SPIisWebServiceInstance serviceInstance)
	{
		if (null == serviceInstance)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		SPServer server = serviceInstance.Server;
		if (null == server)
		{
			return null;
		}
		return GetEndpointUri(server.Address);
	}

	private Uri GetEndpointUri(string hostname)
	{
		if (string.IsNullOrEmpty(hostname))
		{
			throw new ArgumentNullException("hostname");
		}
		SPIisBinding binding = Binding;
		if (binding == null)
		{
			throw new SPException("Invalid endpoint binding.");
		}
		return binding.GetEndpointUri(hostname, Path);
	}

	private string MakeEndpointPath()
	{
		string iisApplicationName = IisWebServiceApplication.IisApplicationName;
		string internalServicePath = IisWebServiceApplication.InternalServicePath;
		string relativeAddress = m_RelativeAddress;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append('/');
		stringBuilder.Append(iisApplicationName);
		if (string.IsNullOrEmpty(internalServicePath))
		{
			if (!string.IsNullOrEmpty(relativeAddress))
			{
				throw new InvalidOperationException(SPResource.GetString("InvalidEndpointAddress"));
			}
			stringBuilder.Append('/');
		}
		else
		{
			if ('/' != internalServicePath[0])
			{
				stringBuilder.Append('/');
			}
			stringBuilder.Append(internalServicePath);
			if (!string.IsNullOrEmpty(relativeAddress))
			{
				if ("/" == internalServicePath)
				{
					throw new InvalidOperationException(SPResource.GetString("InvalidEndpointAddress"));
				}
				if (!internalServicePath.EndsWith("/", StringComparison.Ordinal))
				{
					stringBuilder.Append('/');
				}
				stringBuilder.Append(relativeAddress);
			}
		}
		return stringBuilder.ToString();
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}

	/// <param name="parent"></param>
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", SPResource.GetString("SSVCBRServiceEndpointTitle"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", SPResource.GetString("SSVCBRServiceEndpointDescription"));
		sPBackupRestoreObject.Information.ObjectGroup = SPResource.GetString("SSVCBREndpointObjectGroupName");
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		string a = SPServiceBackupRestoreUtilities.RetrieveDefaultEndpointName(info.Parent.Information);
		if (string.Equals(a, base.Name, StringComparison.Ordinal))
		{
			info.Parent.Information.SetParameter("Microsoft.SharePoint.Administration.SPIisWebServiceEndpoint.DefaultEndPointIdKey", base.Id);
			info.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("SSVCBRDefaultServiceEndpoint"));
		}
		else
		{
			info.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("SSVCBRNonDefaultServiceEndpoint"));
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		return true;
	}
}
