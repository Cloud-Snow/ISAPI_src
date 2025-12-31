using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration;

internal abstract class WCFAwareDomainObject<T, U> : ServiceClient<T, U>, Identifiable where T : ServiceLocator<U>
{
	public DateTime LastChanged { get; set; }

	public long Id { get; set; }

	protected WCFAwareDomainObject(T serviceLocator, long Id, DateTime LastChanged)
		: base(serviceLocator)
	{
		this.LastChanged = LastChanged.ToLocalTime();
		this.Id = Id;
	}

	public override int GetHashCode()
	{
		return Id.GetHashCode();
	}

	public override bool Equals(object o)
	{
		if (MaybeEquals(o))
		{
			return Eq(Id, ((Identifiable)o).Id);
		}
		return false;
	}

	protected bool MaybeEquals(object o)
	{
		if (o != this)
		{
			return o?.GetType().Equals(GetType()) ?? false;
		}
		return true;
	}

	protected static bool Eq(object o1, object o2)
	{
		if (o1 == null || !o1.Equals(o2))
		{
			if (o1 == null)
			{
				return o2 == null;
			}
			return false;
		}
		return true;
	}
}
