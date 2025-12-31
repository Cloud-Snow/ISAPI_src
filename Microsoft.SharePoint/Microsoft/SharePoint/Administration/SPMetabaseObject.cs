using System;
using System.DirectoryServices;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an object that is persisted in the Internet Information Services (IIS) metabase.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPMetabaseObject : IDisposable
{
	private SPMetabaseObject m_Parent;

	private string m_Path;

	private bool m_ParentIsDisposable = true;

	private DirectoryEntry m_DirectoryEntry;

	private bool m_Disposed;

	internal static readonly string s_W3SVC = "IIS://localhost/w3svc";

	internal static readonly string s_MimeMap = "IIS://localhost/mimemap";

	internal static readonly string s_SmtpSvc = "IIS://localhost/smtpsvc";

	/// <summary>Gets a Boolean value that indicates whether the object exists in the metabase.</summary>
	/// <returns>true if the object exists in the metabase; otherwise, false.</returns>
	public bool Exists
	{
		get
		{
			try
			{
				return DirectoryEntry.Exists(MetabasePath);
			}
			catch (COMException ex)
			{
				if (-2147024893 != ex.ErrorCode && -2147463168 != ex.ErrorCode)
				{
					throw;
				}
			}
			return false;
		}
	}

	internal string Path => RelativePath;

	internal string MetabasePath
	{
		get
		{
			if (m_Parent == null)
			{
				return m_Path;
			}
			if (m_Path == "/")
			{
				return m_Parent.MetabasePath;
			}
			return m_Parent.MetabasePath + "/" + m_Path.Trim('/');
		}
	}

	/// <summary>Gets the portion of the metabase path that is specific to the object.</summary>
	/// <returns>A string that contains a portion of the metabase path.</returns>
	protected string RelativePath => m_Path;

	/// <summary>Gets the identifier of the object type that the metabase object represents.</summary>
	/// <returns>A string that contains the object type identifier.</returns>
	protected abstract string SchemaClassName { get; }

	/// <summary>Gets the metabase Active Directory node that corresponds to the object.</summary>
	/// <returns>A System.DirectoryServices.DirectoryEntry object that represents the Active Directory node.</returns>
	protected DirectoryEntry CurrentDirectoryEntry => m_DirectoryEntry;

	protected internal bool ParentIsDisposable
	{
		get
		{
			return m_ParentIsDisposable;
		}
		set
		{
			m_ParentIsDisposable = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPMetabaseObject" /> class to return an instance of an existing site.</summary>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPMetabaseObject" /> object that represents the parent Web site of the directory.</param>
	/// <param name="path">A string that contains the URL path for the virtual directory.</param>
	protected SPMetabaseObject(SPMetabaseObject parent, string path)
	{
		m_Parent = parent;
		m_Path = path;
		m_DirectoryEntry = new DirectoryEntry(MetabasePath);
	}

	/// <summary>Creates the metabase object.</summary>
	public virtual void Provision()
	{
		if (Exists)
		{
			return;
		}
		ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Provisioning the metabase path, {0}", CurrentDirectoryEntry.Path);
		using DirectoryEntry directoryEntry = new DirectoryEntry(m_Parent.MetabasePath);
		DirectoryEntry directoryEntry2 = directoryEntry.Children.Add(m_Path, SchemaClassName);
		directoryEntry2.CommitChanges();
		m_DirectoryEntry.Dispose();
		m_DirectoryEntry = directoryEntry2;
	}

	/// <summary>Destroys the metabase object.</summary>
	public void Unprovision()
	{
		ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Unprovisioning the metabase path, {0}", CurrentDirectoryEntry.Path);
		try
		{
			CurrentDirectoryEntry.DeleteTree();
			ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Successfully unprovisioned metabase object {0}", CurrentDirectoryEntry.Path);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Unable to unprovision metabase object {0}: {1}", CurrentDirectoryEntry.Path, ex.ToString());
		}
	}

	/// <summary>Executes the Invoke method of the corresponding management object.</summary>
	/// <returns>true if the operation succeeds; otherwise, false.</returns>
	/// <param name="method">A string that contains the name of the method to invoke.</param>
	protected bool InvokeMethod(string method)
	{
		ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Invoking metabase method {0}.", method);
		bool result = false;
		try
		{
			CurrentDirectoryEntry.Invoke(method);
			result = true;
			ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Successfully invoked metabase method {0}", method);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unable to invoke metabase method {0}: {1}", method, ex.ToString());
		}
		ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Exiting Method: SPMetabaseObject.InvokeMethod({0})", method);
		return result;
	}

	/// <summary>Commits to the registry all changes made to the metabase object.</summary>
	public void Update()
	{
		int num = 0;
		while (true)
		{
			try
			{
				m_DirectoryEntry.CommitChanges();
				break;
			}
			catch (Exception ex)
			{
				if (num++ <= 3)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Fail to commit to a meta base object [{0}]. Retry no. {1} after a short wait. Exception details: {2}", m_DirectoryEntry, num, ex);
					Thread.Sleep(100);
					continue;
				}
				ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Fail to commit to a meta base object [{0}] after several retries. Giving up. Exception details: {1}", m_DirectoryEntry, ex);
				throw;
			}
		}
	}

	/// <summary>Releases unmanaged resources used by the metabase object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public virtual void Dispose()
	{
		if (!m_Disposed)
		{
			m_Disposed = true;
			m_DirectoryEntry.Dispose();
			if (m_ParentIsDisposable)
			{
				m_Parent.Dispose();
			}
		}
	}
}
