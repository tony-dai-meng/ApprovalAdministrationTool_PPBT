import { describe, expect, it } from 'vitest'
import { sampleDataverse } from '../src/dev/sampleData'
import { DEFAULT_FILTER, loadApprovals } from '../src/services/approvals'
import { CURRENTLY_WITH } from '../src/services/columns'
import { loadFlow } from '../src/services/flow'
import type { Row } from '../src/services/dataverse'
import { validateFilter, withGridFilters, withoutMarker } from '../src/services/filterXml'
import { EMPTY_GRID, type GridState, filterValues, gridFiltersAsFetchXml, toggleStored, visibleApprovals } from '../src/services/grid'
import { DEFAULT_MESSAGE, draftLink, fillTemplate } from '../src/services/reminder'
import { formatXml } from '../src/services/xml'

const load = (filter = DEFAULT_FILTER, dataverse = sampleDataverse()) => loadApprovals(dataverse, filter)
const errors = (filter: string, columns = new Set(['statuscode'])) => validateFilter(filter, columns).filter((problem) => problem.isError).map((problem) => problem.message)

describe('loading approvals', () => {
  it('lists every approval, newest first', async () => {
    expect((await load()).approvals.map((approval) => approval.id)).toEqual(['a8', 'a5', 'a2', 'a3', 'a4', 'a1', 'a6', 'a7'])
  })

  it('says who each is waiting on: only the current step, without those who answered, and nobody once finished', async () => {
    const { approvals } = await load()
    const waiting = Object.fromEntries(approvals.map((approval) => [approval.id, approval.cells[CURRENTLY_WITH].shown]))
    expect(waiting).toEqual({
      a1: 'Ana Sample', a2: 'Cleo Demo; Sam Example', a3: 'N/A', a4: 'Sam Example', a5: 'Ben Placeholder', a6: '', a7: '', a8: 'Avery Admin',
    })
  })

  it('runs the filter, and leaves out its comments', async () => {
    const dataverse = sampleDataverse()
    const { approvals } = await load('<filter><!-- note --><condition attribute="statecode" operator="eq" value="1" /></filter>', dataverse)
    expect(approvals.map((approval) => approval.id)).toEqual(['a6', 'a7'])
    expect(dataverse.queries.join()).not.toContain('note')
  })

  it('reads every page, passing the paging cookie on decoded', async () => {
    const dataverse = sampleDataverse()
    dataverse.pageSize = 3
    expect((await load(DEFAULT_FILTER, dataverse)).approvals).toHaveLength(8)
    expect(dataverse.queries.some((query) => query.includes('&lt;id last=&quot;{A&amp;B}&quot; /&gt;'))).toBe(true)
  })
})

describe('the flow chart', () => {
  const states = async (id: string) => (await loadFlow(sampleDataverse(), id)).steps.map((step) => step.people.map((person) => `${person.id} ${person.state}`))

  it('shows each step of a sequential approval', async () => {
    expect(await states('a1')).toEqual([['sam approved'], ['ana waiting'], ['ben notstarted']])
  })
  it('reads the comment left with a response, trimmed', async () => {
    const dataverse = sampleDataverse()
    const { steps } = await loadFlow(dataverse, 'a1')
    expect(steps.map((step) => step.people[0].comment)).toEqual(['Fine by me & "HR" <b>now</b>.\nCheck the training dates with Ben first.', '', ''])
    dataverse.tables.msdyn_flow_approvalresponse[0].msdyn_flow_approvalresponse_comments = ' \n '
    expect((await loadFlow(dataverse, 'a1')).steps[0].people[0].comment).toBe('')
  })
  it('lists everyone who had a reassigned request, first to last', async () => {
    const dataverse = sampleDataverse()
    const requests = dataverse.tables.msdyn_flow_approvalrequest
    const chain = async () => {
      const [person, ...others] = (await loadFlow(dataverse, 'a1')).steps[1].people
      expect(others).toEqual([])
      return [...person.reassignedFrom, person].map((holder) => `${holder.id} ${holder.state}`)
    }
    expect(await chain()).toEqual(['cleo reassigned', 'ana waiting'])
    const cleos = requests.find((row) => row.msdyn_flow_approvalrequestid === 'a1-1-cleo')!
    const bens: Row = { ...cleos, msdyn_flow_approvalrequestid: 'first', _ownerid_value: 'ben' }
    requests.push(bens)
    cleos._msdyn_flow_approvalrequest_reassignedfrom_value = 'first'
    expect(await chain()).toEqual(['ben reassigned', 'cleo reassigned', 'ana waiting'])
    bens._msdyn_flow_approvalrequest_reassignedfrom_value = 'a1-1-cleo' // pointing at each other must not loop for ever
    expect(await chain()).toEqual(['ben reassigned', 'cleo reassigned', 'ana waiting'])
  })
  it('shows custom responses, and who never answered a finished approval', async () => {
    expect(await states('a5')).toEqual([['ana responded', 'ben waiting']])
    expect(await states('a7')).toEqual([['ben noresponse']])
  })
  it('counts an answer sent on behalf of the only approver as theirs', async () => {
    const dataverse = sampleDataverse()
    dataverse.tables.msdyn_flow_approvalresponse.find((row) => row._msdyn_flow_approvalresponse_approval_value === 'a6')!._ownerid_value = 'admin'
    expect((await loadFlow(dataverse, 'a6')).steps[0].people[0].state).toBe('approved')
  })
})

describe('checking the filter', () => {
  it('accepts valid filters', () => {
    for (const filter of ['', DEFAULT_FILTER, '<filter type="or"><condition attribute="statuscode" operator="in"><value>1</value></condition><filter /></filter>']) {
      expect(validateFilter(filter, new Set(['statuscode']))).toEqual([])
    }
  })
  it.each([
    ['<filter><condition attribute="statuscode" operator="eq" value="1"></filter>', 'not valid'],
    ['<entity />', 'single <filter>'],
    ['<filter><link-entity name="x" /></filter>', 'not allowed'],
    ['<filter type="xor" />', '"and" or "or"'],
    ['<filter>text</filter>', 'Text is not allowed'],
    ['<filter><condition attribute="nope" operator="null" /></filter>', 'no column named'],
    ['<filter><condition attribute="StatusCode" operator="null" /></filter>', 'use "statuscode"'],
    ['<filter><condition attribute="statuscode" operator="eq" /></filter>', 'needs a value'],
    ['<filter><condition attribute="statuscode" operator="between"><value>1</value></condition></filter>', 'exactly two'],
  ])('refuses %s', (filter, message) => { expect(errors(filter).join()).toContain(message) })
  it('only warns about an operator it does not know', () => {
    expect(validateFilter('<filter><condition attribute="statuscode" operator="new-op" /></filter>', null)).toMatchObject([{ isError: false }])
  })
})

describe('the grid', () => {
  it('searches what is shown, sorts, and filters columns together', async () => {
    const { approvals, columns } = await load()
    const ids = (state: Partial<GridState>) => visibleApprovals(approvals, columns, { ...EMPTY_GRID, ...state }).map((approval) => approval.id)
    expect(ids({ search: 'SAM EX' })).toEqual(['a2', 'a4'])
    expect(ids({ filters: { statuscode: ['Pending'], [CURRENTLY_WITH]: ['Ana Sample', 'N/A'] } })).toEqual(['a3', 'a1'])
    expect(ids({ filters: { statuscode: ['Completed', 'Canceled'] }, sort: { column: 'msdyn_flow_approval_title', descending: true } })).toEqual(['a6', 'a7'])
    expect(filterValues(approvals, columns, { ...EMPTY_GRID, filters: { statuscode: ['Canceled'] } }, 'statuscode')).toEqual(['Canceled', 'Completed', 'Pending'])
  })

  it('keeps the same rows filtered when a column switches to stored values', async () => {
    const { approvals } = await load()
    expect(toggleStored(approvals, { ...EMPTY_GRID, filters: { statuscode: ['Pending'] } }, 'statuscode').filters.statuscode).toEqual(['192350001'])
  })

  it('writes its filters into the query, which then returns the same approvals', async () => {
    const { approvals, columns, tableColumns } = await load()
    for (const state of [
      { ...EMPTY_GRID, filters: { statuscode: ['Pending', 'Canceled'], msdyn_flow_approval_result: [''] } },
      { ...EMPTY_GRID, search: 'laptop' },
      { ...EMPTY_GRID, search: 'everyone must' },
    ]) {
      const query = withGridFilters(DEFAULT_FILTER, gridFiltersAsFetchXml(approvals, columns, state))
      expect(errors(query, tableColumns)).toEqual([])
      expect((await load(withoutMarker(query))).approvals.map((item) => item.id)).toEqual(visibleApprovals(approvals, columns, state).map((item) => item.id))
      expect(withGridFilters(query, [])).not.toContain('Grid filters')
    }
  })

  it('keeps an "or" filter intact when adding to it, and only comments on calculated columns', async () => {
    const { approvals, columns } = await load()
    const nodes = gridFiltersAsFetchXml(approvals, columns, { ...EMPTY_GRID, filters: { [CURRENTLY_WITH]: ['N/A'] } })
    expect(nodes.map((node) => formatXml(node)).join()).toMatch(/^<!--Currently With filter|^<!-- ?Currently With filter/)
    const query = withGridFilters('<filter type="or"><condition attribute="statuscode" operator="null" /></filter>', nodes)
    expect(query).toMatch(/^<filter type="and">\s*<filter type="or">/)
  })
})

describe('reminders', () => {
  const values = { approver: 'Ana Sample', title: 'Say [Link]', sender: 'Avery', link: 'https://example.com' }
  it('fills in each placeholder once', () => {
    expect(fillTemplate('[first name] [Approver] "[Title]" [LINK] [Sender] [Other]', values)).toBe('Ana Ana Sample "Say [Link]" https://example.com Avery [Other]')
  })
  it('makes a draft link that cannot be broken out of', () => {
    const link = new URL(draftLink('a@example.com', 'A & B\r\nBcc: x', fillTemplate(DEFAULT_MESSAGE, { ...values, title: 'Q&A &to=x' })))
    expect(link.host).toBe('outlook.office.com')
    expect([...link.searchParams.keys()]).toEqual(['to', 'subject', 'body'])
    expect(link.searchParams.get('subject')).toBe('A & B Bcc: x')
  })
})
