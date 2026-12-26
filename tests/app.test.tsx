import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { App } from '../src/App'
import type { FakeDataverse } from '../src/dev/fakeDataverse'
import { fakeHost } from '../src/dev/fakeHost'
import { sampleDataverse } from '../src/dev/sampleData'
import type { Host } from '../src/host'
import { setWaitSeconds } from '../src/services/actions'

let dataverse: FakeDataverse
let host: Host

beforeAll(() => {
  setWaitSeconds(0)
  HTMLDialogElement.prototype.showModal = function () { this.open = true } // not in jsdom
})
beforeEach(() => { dataverse = sampleDataverse() })
afterEach(cleanup)

async function open(options = '') {
  host = fakeHost(new URLSearchParams(options), dataverse)
  host.openLink = vi.fn(async () => {})
  render(<App host={host} />)
  await screen.findByLabelText('Tick New laptop for Ben')
}
const button = (name: string) => screen.getByRole<HTMLButtonElement>('button', { name })
const tick = (title: string) => fireEvent.click(screen.getByLabelText(`Tick ${title}`))
const rows = () => screen.getAllByLabelText(/^Tick (?!every)/).length

describe('the tool', () => {
  it('in PPTB, offers only Remind and says why', async () => {
    await open()
    for (const name of ['Approve', 'Reject', 'Reassign', 'Cancel']) expect(button(name).disabled).toBe(true)
    expect(button('Remind').disabled).toBe(false)
    screen.getByText(/need a Microsoft Teams sign-in/)
  })

  it('switches every action off for someone who is not an administrator', async () => {
    dataverse = sampleDataverse({ administrator: false })
    await open('teams')
    await screen.findByText(/must be a System Administrator/)
    expect(button('Remind').disabled).toBe(true)
  })

  it('opens an Outlook draft for a reminder and changes nothing', async () => {
    await open()
    tick('Team offsite location')
    fireEvent.click(button('Remind'))
    fireEvent.click(await screen.findByRole('button', { name: 'Open draft' }))
    await waitFor(() => expect(host.openLink).toHaveBeenCalledTimes(1))
    const link = new URL(vi.mocked(host.openLink).mock.calls[0][0])
    expect(link.searchParams.get('to')).toBe('sam@example.com')
    expect(link.searchParams.get('body')).toContain('Hi Sam,')
    expect(dataverse.changes).toEqual([])
  })

  it('approves through the windows, then shows the approval as finished', async () => {
    await open('teams')
    tick('Q3 budget increase')
    fireEvent.click(button('Approve'))
    const window = within(await screen.findByRole('dialog'))
    window.getByDisplayValue(/^Approved by Avery Admin \(administrator\)/)
    fireEvent.click(window.getByRole('button', { name: 'Approve' }))
    fireEvent.click(within(await screen.findByText('1 of 1 approved.').then((text) => text.closest('dialog')!)).getByRole('button', { name: 'OK' }))
    await waitFor(() => expect(screen.getByLabelText<HTMLInputElement>('Tick Q3 budget increase').disabled).toBe(true))
    expect(screen.getByLabelText<HTMLInputElement>('Tick Q3 budget increase').checked).toBe(false)
  })

  it('replaces Approve and Reject with Action for custom responses, and never picks one by itself', async () => {
    await open('teams')
    tick('Team offsite location')
    expect(screen.queryByRole('button', { name: 'Approve' })).toBeNull()
    fireEvent.click(button('Action'))
    expect((await screen.findByRole<HTMLButtonElement>('button', { name: 'Respond' })).disabled).toBe(true)
    fireEvent.change(screen.getByRole('combobox'), { target: { value: 'Porto' } })
    expect(button('Porto').disabled).toBe(false)
  })

  it('searches, copies the search into the query, and runs it', async () => {
    await open()
    fireEvent.click(button('Modify query'))
    fireEvent.change(screen.getByLabelText('Search all columns'), { target: { value: 'laptop' } })
    await waitFor(() => expect(rows()).toBe(1))
    expect(screen.getByLabelText<HTMLTextAreaElement>('Filter').value).toContain('%laptop%')
    fireEvent.click(button('Run'))
    await waitFor(() => expect(screen.getByLabelText<HTMLInputElement>('Search all columns').value).toBe(''))
    await waitFor(() => expect(rows()).toBe(1))
    expect((await host.getSettings())['query.filter']).toContain('%laptop%')
  })

  it('will not run an invalid query', async () => {
    await open()
    fireEvent.click(button('Modify query'))
    fireEvent.change(screen.getByLabelText('Filter'), { target: { value: '<filter><oops /></filter>' } })
    expect(button('Run').disabled).toBe(true)
    screen.getByText(/<oops> is not allowed/)
  })

  it('shows HTML in an approval as text, and opens only web links, outside the tool', async () => {
    dataverse.tables.msdyn_flow_approval.find((row) => row.msdyn_flow_approvalid === 'a2')!.msdyn_flow_approval_details =
      '<img src=x onerror=alert(1)>\n\n[bad](javascript:alert(1)) [good](https://example.com/a)'
    await open()
    tick('New laptop for Ben')
    const good = await screen.findByRole('link', { name: 'good' })
    expect(document.querySelector('.preview img[src="x"]')).toBeNull()
    expect(screen.queryByRole('link', { name: 'bad' })).toBeNull()
    fireEvent.click(good)
    expect(host.openLink).toHaveBeenCalledWith('https://example.com/a')
  })

  it('leaves nothing to act on when loading fails', async () => {
    await open('teams')
    dataverse.fetchXmlQuery = async () => { throw new Error("Error invoking remote method 'x': Error: No access") }
    fireEvent.click(button('Refresh'))
    expect((await screen.findByRole('alert')).textContent).toBe('No access')
    expect(button('Cancel').disabled).toBe(true)
  })
})
