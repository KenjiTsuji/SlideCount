import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import { vi } from 'vitest'
vi.stubGlobal('DOMParser', DOMParser)
vi.stubGlobal('XMLSerializer', XMLSerializer)
