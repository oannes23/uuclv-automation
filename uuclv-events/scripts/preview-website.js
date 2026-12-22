#!/usr/bin/env node
// Preview the website's event lists locally: the real events.js, unmodified
// except for its CONFIG, one iframe per list, reading a feed spreadsheet the
// way the website does (signed out, through gviz).
//
//   node scripts/preview-website.js <feed spreadsheet URL or ID> [port]
//
// rebuildEventCache prints the feed's URL. Changes nothing anywhere.
'use strict';
const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');

const TABS = ['All Upcoming', 'Members', 'Public', 'Flash', 'Worship', 'Socials'];
const arg = process.argv[2] || '';
const id = (arg.match(/\/d\/([\w-]+)/) || [null, arg])[1];
const port = Number(process.argv[3] || 8765);
if (!/^[\w-]{20,}$/.test(id)) {
  console.error('usage: node scripts/preview-website.js <feed spreadsheet URL or ID> [port]');
  process.exit(1);
}

function replaceOnce(text, from, to) {
  if (text.split(from).length !== 2) throw new Error('events.js CONFIG changed; expected exactly one: ' + from);
  return text.replace(from, function () { return to; });
}

function embedPage(tab) {
  let js = fs.readFileSync(path.join(__dirname, '..', 'events.js'), 'utf8');
  js = replaceOnce(js, 'sheetId: "",', 'sheetId: ' + JSON.stringify(id) + ',');
  js = replaceOnce(js, 'sheetTab: "All Upcoming",', 'sheetTab: ' + JSON.stringify(tab) + ',');
  return '<!DOCTYPE html><meta charset="utf-8"><body><div id="uuclv-public-events"></div><script>' + js + '</script>';
}

const indexPage = '<!DOCTYPE html><meta charset="utf-8"><title>Event feed preview</title>' +
  '<style>body{font-family:system-ui;margin:16px}main{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:16px}' +
  'iframe{width:100%;height:420px;border:1px solid #ccc}h2{font-size:1rem}</style><h1>Event feed preview</h1><main>' +
  TABS.map(function (t) {
    return '<section><h2>' + t + '</h2><iframe title="' + t + '" src="/embed?tab=' + encodeURIComponent(t) + '"></iframe></section>';
  }).join('') + '</main>';

http.createServer(function (req, res) {
  const url = new URL(req.url, 'http://localhost');
  const tab = url.searchParams.get('tab');
  const page = url.pathname === '/' ? indexPage
    : url.pathname === '/embed' && TABS.includes(tab) ? embedPage(tab) : null;
  res.writeHead(page ? 200 : 404, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(page || 'Not found');
}).listen(port, '127.0.0.1', function () { console.log('Preview: http://localhost:' + port + '/'); });
