using Microsoft.Extensions.Configuration;
using RDCore.External;
using RDCore.External.Automation;
using RDCore.External.Client;
using RDCore.External.Forms.RDForms;
using RDCore.External.Interaction;
using RDCore.External.Protocol;
using RDCore.SDK.Platform;
using RDCore.SDK.Runtime.Abstract.StdLib;
using RDCore.SDK.Server.Configuration;
using System.Runtime.CompilerServices;

namespace RDCore.Runtime.Support.Host;

/// <summary>
/// The RDForms and Visual Basic 6.0 forms of a program, in windows of the process that runs it: for a host that runs one program (<c>rdc run</c>, a built
/// program). Its automation servers and its UserForms stay where the world it is given reaches them.
/// </summary>
/// <remarks>
/// The handlers of the forms' events run on the windows' thread, so what they do to a control is a plain call. A host decides it in code, for a program
/// that has such a form, and no setting says otherwise: a program with none never loads RDForms, nor the windows it is made of.
/// </remarks>
internal static class InProcessForms
{
    /// <summary>
    /// <paramref name="world"/>, with the program's RDForms and Visual Basic 6.0 forms hosted in this process, and the dialogs that were to be shown over them
    /// by the external host.
    /// </summary>
    /// <param name="world">The world the program reaches otherwise.</param>
    /// <exception cref="InvalidDataException">The settings of the forms cannot be read: the message says which file or value.</exception>
    // the only method that names a type of RDForms' host: compiled only when it is called, as in MachineExternalHost.ComposeRDForms.
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static ExternalWorld Compose(ExternalWorld world)
    {
        var (automation, forms) = RDFormsHosting.Compose(world.Automation, world.Forms, Options());
        return world with
        {
            Automation = automation,
            Forms = forms,
            InProcessFormsFailure = failed => RDFormsHosting.OnFailure(forms, failed),
            Interaction = DialogsOver(RDFormsHosting.DialogsOf(forms), world.Interaction),
        };
    }

    // the dialogs of the program: those the external host was to show over its forms are RDForms' own, or its fallback's where RDForms shows none; any other,
    // such as a console application's, are the program's still.
    internal static IUserInteraction DialogsOver(IUserInteraction? forms, IUserInteraction given)
        => given is not RemoteUserInteraction remote ? given : forms is null ? remote.Fallback : new Dialogs(forms, remote.Fallback);

    // Configuration:Forms, as the external host reads it: the platform's settings file, the application's, the user's, and the environment over them. A value
    // the setting cannot be is what is wrong with the settings, as a file that is not JSON is: whoever runs the program is told of either the same way.
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static FormsOptions Options()
    {
        var configuration = new ConfigurationBuilder()
            .AddJsonFile(Path.Combine(AppContext.BaseDirectory, "appsettings.json"), optional: true)
            .AddPlatformSettings(PlatformEnvironment.Default.SettingsPath, SettingsSchema.Platform)
            .AddUserSettings(UserSettingsStore.PathIn(PlatformEnvironment.Default), SettingsSchema.Platform)
            .AddEnvironmentVariables()
            .Build();
        try
        {
            return configuration.GetSection("Configuration:Forms").Get<FormsOptions>() ?? new FormsOptions();
        }
        catch (InvalidOperationException exception)
        {
            throw new InvalidDataException(exception.Message, exception);
        }
    }

    // the dialogs of RDForms, or the fallback's where its windows cannot be started, as on a machine with no display.
    private sealed class Dialogs(IUserInteraction forms, IUserInteraction fallback) : IUserInteraction
    {
        public VBMsgBoxResult ShowMessage(MessageBoxRequest request, CancellationToken token = default)
        {
            try
            {
                return forms.ShowMessage(request, token);
            }
            catch (AutomationException failure) when (failure.HResult == ExternalProtocol.NoDialogs)
            {
                return fallback.ShowMessage(request, token);
            }
        }

        public string? Prompt(InputBoxRequest request, CancellationToken token = default)
        {
            try
            {
                return forms.Prompt(request, token);
            }
            catch (AutomationException failure) when (failure.HResult == ExternalProtocol.NoDialogs)
            {
                return fallback.Prompt(request, token);
            }
        }
    }
}
