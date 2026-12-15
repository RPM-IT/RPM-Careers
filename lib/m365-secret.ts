export async function getM365Secret() {
 return process.env.M365_CLIENT_SECRET?.trim() ?? '';
}
