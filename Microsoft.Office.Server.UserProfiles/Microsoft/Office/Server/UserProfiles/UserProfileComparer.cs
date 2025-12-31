using System.Collections;
using System.Threading;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileComparer : IComparer
{
	public int Compare(object a, object b)
	{
		return string.Compare(GetName(a), GetName(b), ignoreCase: true, Thread.CurrentThread.CurrentCulture);
	}

	private string GetName(object o)
	{
		if (!(o is UserProfile userProfile))
		{
			return string.Empty;
		}
		string text = (string)userProfile["PreferredName"].Value;
		if (text == null)
		{
			return string.Empty;
		}
		return text;
	}
}
