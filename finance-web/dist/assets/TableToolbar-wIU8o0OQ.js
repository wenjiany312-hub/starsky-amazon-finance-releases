import{c as m,j as s,X as x}from"./index-BDGWAuAC.js";import{D as d}from"./download-U6RtAdeD.js";/**
 * @license lucide-react v0.469.0 - ISC
 *
 * This source code is licensed under the ISC license.
 * See the LICENSE file in the root directory of this source tree.
 */const j=m("Search",[["circle",{cx:"11",cy:"11",r:"8",key:"4ej97u"}],["path",{d:"m21 21-4.3-4.3",key:"1qie3q"}]]);function p({searchValue:c,onSearchChange:i,placeholder:r="输入关键词检索（名称/编号/日期/摘要）",totalCount:e,filteredCount:a,onExportCsv:l,exportLabel:t="导出 CSV",extra:n}){return s.jsxs("div",{className:"table-toolbar",children:[s.jsxs("div",{className:"search-box",children:[s.jsx(j,{size:14,className:"search-icon"}),s.jsx("input",{type:"text",className:"search-input",value:c,onChange:o=>i(o.target.value),placeholder:r}),c&&s.jsx("button",{type:"button",className:"search-clear","aria-label":"清空检索",onClick:()=>i(""),children:s.jsx(x,{size:13})})]}),s.jsxs("div",{className:"action-row",children:[n,s.jsx("span",{className:"pill muted",children:a===e?`共 ${e} 条`:`筛选 ${a} / ${e} 条`}),l&&s.jsxs("button",{type:"button",className:"btn",onClick:l,disabled:a===0,children:[s.jsx(d,{size:13})," ",t]})]})]})}export{p as T};
