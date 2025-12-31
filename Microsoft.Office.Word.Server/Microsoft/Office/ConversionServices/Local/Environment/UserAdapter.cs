using System;
using System.Collections.Generic;
using System.Web;
using Microsoft.Office.ConnectedServices.Identity;
using Microsoft.Office.Web.Common.EnvironmentAdapters;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class UserAdapter : IUserAdapter
{
	internal UserAdapter()
	{
	}

	BaseUser IUserAdapter.DeserializeBaseUser(byte[] serializedBaseUser)
	{
		Log.ShipAssertTag(1832021357u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseUser IUserAdapter.GetBaseUser()
	{
		Log.ShipAssertTag(1832021358u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseUser IUserAdapter.GetBaseUser(HttpContext context)
	{
		Log.ShipAssertTag(1832021359u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseUser IUserAdapter.GetAnonymousBaseUser(HttpContext context)
	{
		Log.ShipAssertTag(635225u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public BaseUser GetUserFromContext(HttpContext context)
	{
		Log.ShipAssertTag(3993694u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseUser IUserAdapter.GetUserFromToken(string configIdentifier, string userToken)
	{
		Log.ShipAssertTag(124689u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	BaseUser IUserAdapter.GetUserFromToken(string userToken, IEnumerable<ITokenAuthenticator> authenticators)
	{
		Log.ShipAssertTag(4478345u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	public IProfileGetUserResponse GetUserProfile(ulong puid)
	{
		Log.ShipAssertTag(5867090u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}
}
