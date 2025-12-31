using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of language packs associated with a solution or Web Part package. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSolutionLanguagePackCollection : SPPersistedChildCollection<SPSolutionLanguagePack>
{
	internal SPSolutionLanguagePackCollection(SPSolution solution)
		: base((SPPersistedObject)solution)
	{
	}

	/// <summary>Adds a language pack with the specified solution file and locale identifier to the collection of language packs associated with a solution. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPSolutionLanguagePack" /> object. </returns>
	/// <param name="path">The path to the solution file for this language pack. </param>
	/// <param name="lcid">The locale identifier for the language pack.  </param>
	public SPSolutionLanguagePack Add(string path, uint lcid)
	{
		SPSolution sPSolution = (SPSolution)base.Parent;
		SPSolutionLanguagePack sPSolutionLanguagePack = null;
		SPSolution.EnsureSolutionOperationPermission();
		SPFarmSolutionPackage sPFarmSolutionPackage = SPSolutionLanguagePack.CreateSolutionPackageFromFile(path);
		try
		{
			return sPSolution.AddLanguagePack(sPFarmSolutionPackage, path, lcid);
		}
		finally
		{
			SPSolutionLanguagePack.DeleteTempDir(sPFarmSolutionPackage.CabFileLocation);
		}
	}

	/// <summary>Removes the language pack with the specified locale identifier from the collection of language packs.</summary>
	/// <param name="lcid">The locale identifier for the language pack to be removed.</param>
	public void Remove(uint lcid)
	{
		SPSolution sPSolution = (SPSolution)base.Parent;
		sPSolution.RemoveLanguagePack(lcid);
	}

	/// <summary>Removes the language pack with the specified GUID from the collection of language packs.</summary>
	/// <param name="id">The GUID associated with this language pack. </param>
	public override void Remove(Guid id)
	{
		SPSolutionLanguagePack sPSolutionLanguagePack = base[id];
		Remove(sPSolutionLanguagePack.LocaleId);
	}
}
