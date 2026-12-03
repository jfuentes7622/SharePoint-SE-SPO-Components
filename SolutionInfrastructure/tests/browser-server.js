'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const ts = require('typescript');
const project = path.resolve(__dirname, '..');
const source = path.join(project, 'src', 'webparts', 'solutionInfrastructure');
function script() {
  const factories = [];
  function collect(directory) {
    fs.readdirSync(directory).forEach(name => {
      const filename = path.join(directory, name);
      if (fs.statSync(filename).isDirectory()) { collect(filename); return; }
      if (!/\.tsx?$/.test(name) || /\.d\.ts$/.test(name)) { return; }
      const id = path.relative(source, filename).replace(/\\/g, '/').replace(/\.tsx?$/, '');
      const compiled = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
        fileName: filename,
        compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
      }).outputText;
      factories.push('factories[' + JSON.stringify(id) + ']=function(exports,require){' + compiled + '};\n');
    });
  }
  collect(source);
  const permissions = ts.transpileModule(fs.readFileSync(require.resolve('@microsoft/sp-page-context/lib/SPPermission.js'), 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5 }
  }).outputText;
  let content = 'window.addEventListener("error",function(event){var error=document.createElement("pre");' +
    'error.setAttribute("role","alert");error.textContent="Mock Script Error: "+event.message;document.body.appendChild(error);});\n' +
    'var modules = {}, factories = {}, loaded = {};\n' +
    '(function(exports){' + fs.readFileSync(path.join(project, '..', 'scripts', 'generated-values.js'), 'utf8') +
    '})(modules.generatedValues={});\n' +
    '(function(exports){' + permissions + '})(modules.permissions={});\n' +
    'function lookup(name,from) {' +
    'if(name==="react")return React;' +
    'if(name==="react-dom")return ReactDOM;' +
    'if(name==="jszip")return JSZip;' +
    'if(name==="js-sha256")return {sha256:sha256};' +
    'if(name==="../../../../scripts/generated-values"||name==="../../../../../scripts/generated-values")return modules.generatedValues;' +
    'if(name==="SolutionInfrastructureWebPartStrings")return window.simStrings;' +
    'if(name==="@microsoft/sp-http")return {SPHttpClient:{configurations:{v1:{}}}};' +
    'if(name==="@microsoft/sp-page-context")return {SPPermission:modules.permissions.default};' +
    'if(name==="../../../config/package-solution.json")return ' + JSON.stringify(require('../config/package-solution.json')) + ';' +
    'if(name.indexOf(".css")>=0)return {};' +
    'if(name.charAt(0)==="."){var parts=(from||"").split("/");parts.pop();' +
    'name.split("/").forEach(function(part){if(part==="..")parts.pop();else if(part!==".")parts.push(part);});' +
    'return load(parts.join("/"));}' +
    'throw new Error("Unexpected browser fixture import "+name);}\n';
  content += factories.join('') +
    'function load(id){if(loaded[id])return loaded[id];if(!factories[id])throw new Error("Missing browser module "+id);' +
    'var exports=loaded[id]={};factories[id](exports,function(name){return lookup(name,id);});return exports;}\n';
  const aliases = { engine: 'engine', viewDesigner: 'viewDesigner', pagePortability: 'pagePortability', data: 'dataEngine', package: 'solutionPackage',
    access: 'managerAccess', store: 'SharePointStore', accessPane: 'components/ManagerAccessPane', viewDialog: 'components/ViewDesigner',
    dataDesigner: 'components/DataDesigner', resourceDialog: 'components/ResourceTransferDialog', manager: 'components/Manager' };
  Object.keys(aliases).forEach(name => {
    content += 'modules.' + name + '=load(' + JSON.stringify(aliases[name]) + ');\n';
  });
  return content + '(function(module){' + fs.readFileSync(path.join(__dirname, 'access-fixture.js'), 'utf8') +
    '})(modules.accessMock={exports:{}});\n' + fs.readFileSync(path.join(__dirname, 'browser-fixture.js'), 'utf8');
}
const files = {
  '/react.js': path.join(project, 'node_modules', 'react', 'dist', 'react.js'),
  '/react-dom.js': path.join(project, 'node_modules', 'react-dom', 'dist', 'react-dom.js'),
  '/jszip.js': path.join(project, 'node_modules', 'jszip', 'dist', 'jszip.js'),
  '/sha256.js': path.join(project, 'node_modules', 'js-sha256', 'build', 'sha256.min.js'),
  '/strings.js': path.join(source, 'loc', 'en-us.js'),
  '/style.css': path.join(source, 'components', 'Manager.css'),
  '/help.css': path.join(source, 'components', 'SolutionHelp.css'),
  '/inventory.css': path.join(source, 'components', 'InventoryPanel.css')
};
const server = http.createServer((request, response) => {
  response.setHeader('Cache-Control', 'no-store');
  if (request.url === '/' || request.url === '/workflow-tests') {
    response.setHeader('Content-Type', 'text/html;charset=utf-8');
    response.end('<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Solution manager local mock</title>' +
      '<link rel="stylesheet" href="/style.css"><link rel="stylesheet" href="/help.css"><link rel="stylesheet" href="/inventory.css">' +
      '</head><body><p>LOCAL MOCK: no SharePoint requests or deployment.</p><div id="app"></div>' +
      '<script src="/react.js"></script><script src="/react-dom.js"></script><script src="/jszip.js"></script><script src="/sha256.js"></script>' +
      '<script>function define(deps,factory){window.simStrings=factory();}</script>' +
      '<script src="/strings.js"></script><script src="/app.js"></script></body></html>');
  } else if (request.url === '/app.js') {
    response.setHeader('Content-Type', 'application/javascript;charset=utf-8');
    response.end(script());
  } else if (files[request.url]) {
    response.setHeader('Content-Type', /\.css$/.test(request.url) ? 'text/css' : 'application/javascript');
    response.end(fs.readFileSync(files[request.url]));
  } else { response.statusCode = 404; response.end('Not found'); }
});
server.listen(0, '127.0.0.1', () => {
  console.log('READY http://127.0.0.1:' + server.address().port);
});
