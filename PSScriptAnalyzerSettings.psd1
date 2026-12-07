@{
    # Run every default rule, and report warnings. The workflow fails only on errors.
    Severity     = @('Error', 'Warning')

    ExcludeRules = @(
        # The Nutanix scripts take -UserName and -Password on purpose: the password can be a
        # string or a SecureString, and the old -nxUser and -nxPassword names stay as aliases.
        # A PSCredential parameter would break wrappers around the 2019 scripts.
        'PSAvoidUsingUsernameAndPasswordParams',

        # The scripts log progress to the console on purpose.
        'PSAvoidUsingWriteHost'
    )
}
