import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { App } from '../src/App'
import type { FakeDataverse } from '../src/dev/fakeDataverse'
import { FakeAccount, fakeHost } from '../src/dev/fakeHost'
import { sampleDataverse } from '../src/dev/sampleData'
import type { Host } from '../src/host'
import { setWaitSeconds } from '../src/services/actions'

let dataverse: FakeDataverse
let host: Host & { accounts: Record<string, FakeAccount> }

beforeAll(() => {
  setWaitSeconds(0)
  FakeAccount.signInTime = 0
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
  it('asks for a Microsoft sign-in when an action first needs it, then carries on', async () => {
    FakeAccount.signInTime = 100
    await open()
    tick('Q3 budget increase')
    fireEvent.click(button('Approve'))
    fireEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: 'Approve' }))
    expect((await screen.findByLabelText('Sign-in code')).textContent).toBe('SAMPLE123')
    expect(host.accounts[''].calls).toEqual([])
    fireEvent.click(button('Open login.microsoft.com/device'))
    expect(host.openLink).toHaveBeenCalledWith('https://login.microsoft.com/device')
    await screen.findByText('1 of 1 approved.')
    FakeAccount.signInTime = 0
  })

  it('does nothing if the sign-in is cancelled', async () => {
    FakeAccount.signInTime = 60_000
    await open()
    tick('Q3 budget increase')
    fireEvent.click(button('Approve'))
    fireEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: 'Approve' }))
    await screen.findByLabelText('Sign-in code')
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: 'Cancel' }))
    await waitFor(() => expect(button('Approve').disabled).toBe(false))
    expect(dataverse.changes).toEqual([])
    FakeAccount.signInTime = 0
  })

  it("offers your own app registration when Microsoft's Teams sign-in is refused", async () => {
    await open('blocked')
    tick('Q3 budget increase')
    fireEvent.click(button('Cancel'))
    fireEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: 'Cancel approval' }))
    const box = await screen.findByLabelText('Application (client) ID')
    screen.getByText(/AADSTS65002/)
    fireEvent.change(box, { target: { value: 'not an id' } })
    expect(button('OK').disabled).toBe(true)
    const id = '11111111-2222-3333-4444-555555555555'
    fireEvent.change(box, { target: { value: id } })
    fireEvent.click(button('OK'))
    await screen.findByText('1 of 1 cancelled.')
    expect((await host.getSettings())['signIn.clientId']).toBe(id)
  })

  it('offers to give back rows left behind, then to finish the batch', async () => {
    await open('signedin&leftover')
    fireEvent.click(await screen.findByRole('button', { name: 'Give back' }))
    await screen.findByText('New laptop for Ben: given back to Sam Example')
    fireEvent.click(button('OK'))
    fireEvent.click(await screen.findByRole('button', { name: 'Try again' }))
    await screen.findByText('2 of 2 approved.')
    expect(await host.getSettings()).toMatchObject({ 'journal.rows': [], 'journal.batches': [] })
  })

  it('keeps an unfinished batch if the sign-in to finish it is cancelled', async () => {
    FakeAccount.signInTime = 60_000
    await open('leftover')
    fireEvent.click(await screen.findByRole('button', { name: 'No' }))
    fireEvent.click(await screen.findByRole('button', { name: 'Try again' }))
    await screen.findByLabelText('Sign-in code')
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: 'Cancel' }))
    await waitFor(() => expect(screen.queryByRole('dialog')).toBeNull())
    expect((await host.getSettings())['journal.batches']).toHaveLength(1)
    FakeAccount.signInTime = 0
  })

  it('sends reminders from the mailbox', async () => {
    await open('signedin')
    tick('New laptop for Ben')
    fireEvent.click(button('Remind'))
    fireEvent.click(await screen.findByRole('button', { name: 'Send 2 reminders' }))
    await screen.findByText('2 of 2 reminded.')
    expect(host.accounts[''].emails.map((email) => email.toRecipients[0].emailAddress.address).sort()).toEqual(['cleo@example.com', 'sam@example.com'])
  })

  it('shows a comment while its speech bubble is hovered or focused', async () => {
    await open()
    fireEvent.click(screen.getByText('Q3 budget increase'))
    const bubble = await screen.findByRole('button', { name: 'Comment by Sam Example' })
    expect(screen.getAllByRole('button', { name: /^Comment by/ })).toHaveLength(1)
    expect(screen.queryByRole('tooltip')).toBeNull()
    fireEvent.mouseEnter(bubble)
    expect(screen.getByRole('tooltip').textContent).toBe('Sam Example commented:\nFine by me & "HR" <b>now</b>.\nCheck the training dates with Ben first.')
    fireEvent.mouseLeave(bubble.parentElement!)
    expect(screen.queryByRole('tooltip')).toBeNull()
    fireEvent.focus(bubble)
    screen.getByRole('tooltip')
    fireEvent.keyDown(bubble, { key: 'Escape' })
    expect(screen.queryByRole('tooltip')).toBeNull()
  })

  it('undoes and redoes query edits, including those made by the grid', async () => {
    await open()
    fireEvent.click(button('Modify query'))
    const editor = screen.getByLabelText<HTMLTextAreaElement>('Filter')
    const before = editor.value
    fireEvent.change(screen.getByLabelText('Search all columns'), { target: { value: 'laptop' } })
    await waitFor(() => expect(editor.value).toContain('laptop'))
    fireEvent.keyDown(editor, { key: 'z', ctrlKey: true })
    expect(editor.value).toBe(before)
    fireEvent.keyDown(editor, { key: 'y', ctrlKey: true })
    expect(editor.value).toContain('laptop')
  })

  it('switches every action off for someone who is not an administrator', async () => {
    dataverse = sampleDataverse({ administrator: false })
    await open('signedin')
    await screen.findByText(/must be a System Administrator/)
    for (const name of ['Approve', 'Reject', 'Reassign', 'Cancel', 'Remind']) expect(button(name).disabled).toBe(true)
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
    await open('signedin')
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
    await open('signedin')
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
    await open('signedin')
    dataverse.fetchXmlQuery = async () => { throw new Error("Error invoking remote method 'x': Error: No access") }
    fireEvent.click(button('Refresh'))
    expect((await screen.findByRole('alert')).textContent).toBe('No access')
    expect(button('Cancel').disabled).toBe(true)
  })
})
