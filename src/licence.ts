export const PRODUCT_ID = "9qN-xYKbQDxmIzG1ZknNXQ==";
export const BUY_URL = "https://inducive.gumroad.com/l/deck-on-your-template";
export const PREVIEW_SLIDES = 3;

export type Post = (url: string, body: string) => Promise<{ status: number; json: unknown }>;

type Reply = { success?: boolean; purchase?: { test?: boolean; refunded?: boolean; chargebacked?: boolean; disputed?: boolean; dispute_won?: boolean } };

export async function checkLicence(key: string, post: Post, product = PRODUCT_ID): Promise<boolean> {
  const body = new URLSearchParams({ product_id: product, license_key: key.trim(), increment_uses_count: "false" }).toString();
  const { status, json } = await post("https://api.gumroad.com/v2/licenses/verify", body);
  if (status >= 500) throw new Error("Gumroad did not answer. Try again in a minute.");
  const reply = json as Reply;
  const purchase = reply.purchase;
  return reply.success === true && !purchase?.test && !purchase?.refunded && !purchase?.chargebacked && (!purchase?.disputed || purchase.dispute_won === true);
}
