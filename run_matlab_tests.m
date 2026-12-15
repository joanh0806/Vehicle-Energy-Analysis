% RUN_MATLAB_TESTS Run the repository's MATLAB unit tests.
% Execute this script from the MATLAB command window:
%   run_matlab_tests
%
% The repository root is determined from this script's own location, so the
% tests can be found even when the current folder is not the repository root.

scriptPath = mfilename('fullpath');
repoRoot = fileparts(scriptPath);

matlabFolder = fullfile(repoRoot, 'matlab');
testFile = fullfile(matlabFolder, 'tests', 'TestNevPreprocessExcel.m');

assert(isfolder(matlabFolder), ...
    'MATLAB source folder not found: %s', matlabFolder);
assert(isfile(testFile), ...
    'MATLAB test file not found: %s', testFile);

addpath(genpath(matlabFolder));

suite = testsuite(testFile);
testResults = run(suite);

disp(table(testResults));
