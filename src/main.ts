import { mountDemo } from './demo/app.ts'

const root = document.querySelector<HTMLDivElement>('#app')
if (root) {
	mountDemo(root)
}
