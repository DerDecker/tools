@{
    Severity     = 'Error', 'Warning'
    ExcludeRules = @(
        'PSAvoidUsingWriteHost'                       # The scripts talk to a person at the screen
        'PSReviewUnusedParameter'                     # Does not see that a function inside the script uses the parameter
        'PSUseShouldProcessForStateChangingFunctions' # Only looks at the names of functions, and these are internal
        'PSUseSingularNouns'                          # The same
    )
    Rules        = @{
        # Finds syntax that only one of the two versions knows
        PSUseCompatibleSyntax = @{ Enable = $true; TargetVersions = '5.1', '7.0' }
    }
}
