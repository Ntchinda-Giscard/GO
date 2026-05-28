package main

import "fmt"

func main() {
	fmt.Println("Welcome to this Conference booking application")
	//Arrays()
	//PointerMain()

	v := 1
	incr(&v)
	// side effect: v is now 2
	fmt.Println(incr(&v)) // "3" (and v is 3
}

func incr(p *int) int {
	*p++ // increments what p points to; does not change p
	return *p
}
