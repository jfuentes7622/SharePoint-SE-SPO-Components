'use strict';
var build = require('@microsoft/sp-build-web');
build.tslint.setConfig({ lintConfig: require('./tslint.json'), displayAsWarning: false });
require('../scripts/collect-solution-package')(build, __dirname);
build.initialize(require('gulp'));
