import { render, screen } from '@testing-library/react'
import { describe, expect, it } from 'vite-plus/test'
import { App } from './App'

describe('the demo app', () => {
  it('mounts the empty app', () => {
    render(<App />)
    expect(screen.getByText('opendoc')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Open document' })).toBeInTheDocument()
    expect(screen.getAllByRole('button')).toHaveLength(1)
    expect(screen.queryByRole('button', { name: /save/i })).not.toBeInTheDocument()
    expect(screen.getByText('No document open.')).toBeInTheDocument()
    expect(screen.getByText('Choose a document to read its pages here.')).toBeInTheDocument()
    expect(document.querySelector('input[type=file]')).toHaveAttribute('accept', '.doc,.docx')
  })
})
