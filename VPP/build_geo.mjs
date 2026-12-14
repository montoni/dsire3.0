// Converts us-atlas pre-projected (Albers USA, 975x610) state shapes into SVG path strings.
import fs from 'fs';
import * as topojson from 'topojson-client';
import { geoPath } from 'd3-geo';
const us = JSON.parse(fs.readFileSync('node_modules/us-atlas/states-albers-10m.json'));
const states = topojson.feature(us, us.objects.states).features;
const path = geoPath().digits(1);
const rows = states.map(f => {
  const [cx, cy] = path.centroid(f);
  return { state: f.properties.name, fips: f.id, d: path(f), cx: +cx.toFixed(1), cy: +cy.toFixed(1) };
});
const code = fs.readFileSync(new URL(import.meta.url).pathname, 'utf8');
fs.writeFileSync('/home/claude/out_us_states.json', JSON.stringify({ rows, meta: [
  { label: 'build_geo.mjs', value: code, type: 'code', lang: 'javascript' },
  { label: 'Input', value: 'us-atlas states-albers-10m.json (US Census cartographic boundaries, Albers USA, 975x610)' } ] }));
console.log(rows.length, fs.statSync('/home/claude/out_us_states.json').size);
