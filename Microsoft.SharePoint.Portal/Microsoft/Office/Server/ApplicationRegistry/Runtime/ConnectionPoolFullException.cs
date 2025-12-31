using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an exception that is thrown when the maximum number of connections that are modeling in metadata for an LobSystemInstance is exceeded. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ConnectionPoolFullException : RuntimeException
{
	private LobSystemInstance systeminstance;

	private int PoolSize = -1;

	public ConnectionPoolFullException()
	{
	}

	/// <param name="instance"></param>
	/// <param name="poolsize"></param>
	public ConnectionPoolFullException(LobSystemInstance instance, int poolsize)
	{
		systeminstance = instance;
		PoolSize = poolsize;
	}

	/// <param name="poolsize"></param>
	public ConnectionPoolFullException(int poolsize)
	{
		PoolSize = poolsize;
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected ConnectionPoolFullException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			PoolSize = info.GetInt32("connectionPoolPoolSizeId");
			systeminstance = LobSystemInstance.GetById(info.GetUInt32("connectionPoolSystemId"));
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("connectionPoolPoolSizeId", PoolSize);
			info.AddValue("connectionPoolSystemId", systeminstance.Id);
		}
	}

	public override string ToString()
	{
		if (systeminstance == null)
		{
			return string.Format(CultureInfo.CurrentCulture, "{0} PoolSize={1}", new object[2] { base.Message, PoolSize });
		}
		return string.Format(CultureInfo.CurrentCulture, "{0} System={1}(id={2}) PoolSize={3}", base.Message, systeminstance.Name, systeminstance.Id, PoolSize);
	}
}
