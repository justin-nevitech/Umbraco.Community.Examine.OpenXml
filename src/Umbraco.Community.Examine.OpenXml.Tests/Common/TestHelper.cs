using Microsoft.Extensions.Logging;
using Moq;
using Umbraco.Cms.Core.DependencyInjection;
using Umbraco.Cms.Core.IO;
using Umbraco.Cms.Core.Scoping;
using Umbraco.Cms.Core.Strings;

namespace Umbraco.Community.Examine.OpenXml.Tests;

public static class TestHelper
{
    public static string GetTestFilePath(string fileName)
    {
        return Path.Combine(AppContext.BaseDirectory, "TestFiles", fileName);
    }

    public static Stream GetTestFileStream(string fileName)
    {
        var path = GetTestFilePath(fileName);
        return File.OpenRead(path);
    }

    /// <summary>
    ///     Builds a <see cref="MediaFileManager" /> over the supplied file system.
    /// </summary>
    /// <remarks>
    ///     From Umbraco 18 the public constructor resolves <c>Lazy&lt;ICoreScopeProvider&gt;</c> from
    ///     <see cref="StaticServiceProvider" />, which Umbraco populates during boot. These tests never
    ///     boot Umbraco, so the locator is seeded here with a stub. On Umbraco 17 the constructor
    ///     does not touch the locator and the assignment is simply inert, which keeps this one helper
    ///     valid for every supported major.
    ///     From Umbraco 19 the constructor takes <c>Lazy&lt;ICoreScopeProvider&gt;</c> directly, so the
    ///     constructor is chosen by reflection: the public one with the most parameters that can all be
    ///     supplied from the arguments below.
    /// </remarks>
    public static MediaFileManager CreateMediaFileManager(IFileSystem fileSystem)
    {
        StaticServiceProvider.Instance = StubServiceProvider.Instance;

        var arguments = new Dictionary<Type, object>
        {
            [typeof(IFileSystem)] = fileSystem,
            [typeof(IMediaPathScheme)] = Mock.Of<IMediaPathScheme>(),
            [typeof(ILogger<MediaFileManager>)] = Mock.Of<ILogger<MediaFileManager>>(),
            [typeof(IShortStringHelper)] = Mock.Of<IShortStringHelper>(),
            [typeof(IServiceProvider)] = StubServiceProvider.Instance,
            [typeof(Lazy<ICoreScopeProvider>)] = StubServiceProvider.CoreScopeProvider
        };

        var constructor = typeof(MediaFileManager).GetConstructors()
            .Where(c => c.GetParameters().All(p => arguments.ContainsKey(p.ParameterType)))
            .OrderByDescending(c => c.GetParameters().Length)
            .First();

        return (MediaFileManager)constructor.Invoke(
            constructor.GetParameters().Select(p => arguments[p.ParameterType]).ToArray());
    }

    /// <summary>
    ///     Resolves only what <see cref="MediaFileManager" /> asks of the service locator.
    /// </summary>
    private sealed class StubServiceProvider : IServiceProvider
    {
        public static readonly StubServiceProvider Instance = new();

        public static readonly Lazy<ICoreScopeProvider> CoreScopeProvider = new(Mock.Of<ICoreScopeProvider>);

        public object? GetService(Type serviceType) =>
            serviceType == typeof(Lazy<ICoreScopeProvider>) ? CoreScopeProvider : null;
    }
}
