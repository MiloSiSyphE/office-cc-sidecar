import { tr, systemText } from '../i18n'
import { failureMessage, visibilityReport, type Failure, type Visibility } from '../visibility'

function SheetVisibility({entry}:{entry:ReturnType<typeof visibilityReport>['completed'][number]}) {
  return <li className="visibility-sheet">
    <b>{[entry.sheet,...entry.dimensions.map(d=>d.label)].filter(Boolean).join(' · ')}</b>
    {entry.dimensions.map(d=>!!d.hiddenSpans?.length &&
      <p key={d.axis}>{d.axis==='rows'?tr('已隐藏行','Hidden rows'):tr('已隐藏列','Hidden columns')}　{d.hiddenSpans.join(tr('、',', '))}</p>)}
    {entry.dimensions.map(d=>!!d.unknown?.length &&
      <p key={d.axis}>{d.axis==='rows'?tr('未核实行','Unverified rows'):tr('未核实列','Unverified columns')}　{d.unknown.join(tr('、',', '))}</p>)}
    {!!entry.probes.length || !!entry.message ? <details>
      <summary>{entry.incomplete?tr('技术详情','Technical details'):tr('已通过分段复查 · 技术详情','Verified by range · Details')}</summary>
      {entry.message && <p>{entry.message}</p>}
      {entry.dimensions.map(d=>d.address && <p key={d.axis}>{d.address} · {tr('探测 '+d.probes+' 次',d.probes+(d.probes===1?' probe':' probes'))}</p>)}
      {entry.probes.map((e,i)=><p key={i}>{e.method} · {e.address} · {e.rows}{tr(' 行 × ',' rows × ')}{e.cols}{tr(' 列',' columns')}</p>)}
    </details> : null}
  </li>
}

export function DiagnosticDetails({result}:{result:ReturnType<typeof visibilityReport>}) {
  const {incomplete,completed,other,problemCount}=result
  return <>
    {!!completed.length && <details className="visibility-details" open={completed.length===1 || completed.some(g=>g.dimensions.some(d=>d.hiddenSpans?.length))}>
      <summary>{tr('隐藏行列检查 · '+completed.length+' 张工作表','Hidden rows and columns · '+completed.length+(completed.length===1?' sheet':' sheets'))}</summary>
      <ul>{completed.map(entry=><SheetVisibility entry={entry} key={entry.sheet}/>)}</ul>
    </details>}
    {!!problemCount && <div className="diagnostic-failures">
      <strong>{tr(problemCount+' 项未完成，统计仅覆盖已检查范围',problemCount+' incomplete. Counts cover only checked ranges.')}</strong>
      <ul>
        {incomplete.map(entry=><SheetVisibility entry={entry} key={entry.sheet}/>)}
        {other.map((failure,i)=><li key={i}>
          <b>{[failure.sheet,systemText(failure.item)].filter(Boolean).join(' · ')}</b>
          <p>{failureMessage([failure]) || tr('未返回具体原因','No details available')}</p>
        </li>)}
      </ul>
    </div>}
  </>
}

export type DiagnosticData={visibility?:Visibility[];failures?:Failure[]}
